"""
app.py — AvaliaPro v2.0 • Fluxo Guiado NBR 14.653 (SisReN / SisDEA)
Interface passo a passo intuitiva para Engenharia de Avaliações (CAIXA).
"""
import io
import math
import os
import time
import itertools
import json
import re
import base64
import hashlib
import hmac
import unicodedata
import urllib.parse
import urllib.request
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import streamlit as st
import streamlit.components.v1 as components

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
    from google.oauth2.credentials import Credentials as OAuthCredentials
    from google.auth.transport.requests import Request as GoogleAuthRequest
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
PASTA_CALCULOS_LAUDOS = "Calculos_Laudos"
PASTA_BASES_MESCLADAS = "_Bases_Mescladas"
ARQ_TABELA_SETOR_DRIVE = "Tabela_Setor_Urbano_Bairros.xlsx"

ESCALA_SETOR_URBANO_CRITERIOS = {
    5: ("Alto", "Polos econômicos, alto padrão, comércio em expansão, total autonomia, excelente infraestrutura e serviços."),
    4: ("Médio-Alto", "Alto padrão residencial ou forte comércio local/logístico, adensamento urbano, alta autonomia e acesso estratégico."),
    3: ("Médio", "Bairros tradicionais e consolidados, estrutura consolidada, comércio de conveniência e predominância residencial."),
    2: ("Médio-Baixo", "Loteamentos, expansões recentes ou áreas periféricas, infraestrutura básica, perfil bairro-dormitório com dependência comercial."),
    1: ("Baixo", "Áreas com vulnerabilidade social/urbana severa, ocupações irregulares ou déficit de saneamento e equipamentos."),
}

# Tabela semente oficial (baseada na planilha Setor Urbano Cidades Vale do Aço.xlsx)
TABELA_SETOR_URBANO_SEMENTE = [
    # Coronel Fabriciano
    {"Cidade": "Coronel Fabriciano", "Bairro": "Centro", "Setor": 5, "Nivel": "Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Giovannini", "Setor": 5, "Nivel": "Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Amaro Lanari", "Setor": 4, "Nivel": "Médio-Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Santa Helena", "Setor": 4, "Nivel": "Médio-Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Caladinho", "Setor": 4, "Nivel": "Médio-Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Aldeia do Lago", "Setor": 4, "Nivel": "Médio-Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Belvedere", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Res. Belvedere", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Mangueiras", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Floresta", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Santa Cruz", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Nova Tijuca", "Setor": 2, "Nivel": "Médio-Baixo", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Res. Pomar", "Setor": 2, "Nivel": "Médio-Baixo", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Recanto Verde", "Setor": 2, "Nivel": "Médio-Baixo", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "São Vicente", "Setor": 2, "Nivel": "Médio-Baixo", "Origem": "Tabela Oficial"},
    {"Cidade": "Coronel Fabriciano", "Bairro": "Santa Terezinha II", "Setor": 1, "Nivel": "Baixo", "Origem": "Tabela Oficial"},
    # Santana do Paraíso
    {"Cidade": "Santana do Paraíso", "Bairro": "Cidade Nova", "Setor": 5, "Nivel": "Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Res. Bethânia", "Setor": 4, "Nivel": "Médio-Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Parque Caravelas", "Setor": 4, "Nivel": "Médio-Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Parque Veneza", "Setor": 4, "Nivel": "Médio-Alto", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Jardim Vitória", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Bom Pastor", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Res. Bethânia Paraíso", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Bairro Industrial", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Residencial Paraíso", "Setor": 3, "Nivel": "Médio", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Jardim Vitória II", "Setor": 2, "Nivel": "Médio-Baixo", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Res. Bom Pastor", "Setor": 2, "Nivel": "Médio-Baixo", "Origem": "Tabela Oficial"},
    {"Cidade": "Santana do Paraíso", "Bairro": "Expansão do Res. Bethânia", "Setor": 2, "Nivel": "Médio-Baixo", "Origem": "Tabela Oficial"},
]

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
        1: "Baixo", 2: "Médio-Baixo", 3: "Médio",
        4: "Médio-Alto", 5: "Alto",
    },
    "VARANDA": {0: "Sem varanda", 1: "Comum", 2: "Gourmet"},
    "LAZER": {1: "Sem lazer", 2: "Básica", 3: "Básica + Piscina"},
    "ELEVADOR": {0: "Sem elevador", 1: "Com elevador"},
    "OFERTA": {0: "Oferta", 1: "Transação"},
}

IGNORA_COLUNAS_VAR = (
    "HABILITADO", "STATUS", "ID", "DADO", "ENDERE", "COMPLEMENTO", "BAIRRO", "INFORMANTE", "TELEFONE",
    "FONE", "CONTATO", "LINK", "ORIGEM", "FONTE", "OBSERVA", "ARQUIVO", "CIDADE",
    "UF", "CEP", "TIPOLOGIA", "LATITUDE", "LONGITUDE", "VALOR TOTAL", "VALOR UNIT",
    "DATA", "CD_SETOR", "RASTREIO",
)

# Planilha-Mãe Padrão Universal (SisReN + SisDEA Web + Variáveis Fixas e Coringas CAIXA/NBR)
COLUNAS_PLANILHA_MAE_PADRAO = [
    # Controle SisReN (False = linha marcada com '*' / desabilitada)
    "Habilitado",
    # Identificação (Padrão SisReN)
    "Endereço",
    "Complemento",
    "Bairro",
    "Cidade",
    "UF",
    "CEP",
    "Informante",
    "Telefone",
    "Link_Anuncio",
    "Tipologia",
    "Data_Coleta",
    # Localização, Geo e Socioeconômico (SisReN + SisDEA Web)
    "Latitude",
    "Longitude",
    "Setor Urbano",
    "Renda Censitária (IBGE)",
    "PGV Prefeitura",
    "Distância ao Polo (m)",
    "Localização / Vocação",
    "Infraestrutura Urbana",
    # Dimensões e Terreno
    "Área Privativa (m²)",
    "Área Total (m²)",
    "Área Terreno (m²)",
    "Testada / Frente (m)",
    "Topografia",
    "Situação na Quadra",
    "Relação Terreno/Construção",
    # Qualidade Construtiva e Pavimentos (CAIXA / SisReN / SisDEA Web)
    "Padrão de Acabamento",
    "Estado de Conservação",
    "Idade Aparente",
    "Nº de Pavimentos",
    "Andar",
    "Elevador",
    "Andar_Sem_Elevador",
    "Andar_Com_Elevador",
    # Programa de Necessidades e Variáveis Coringas
    "Dormitórios",
    "Suítes",
    "Banheiros",
    "Total Geral de Vagas",
    "Vagas Cobertas",
    "Varanda",
    "Infra Lazer",
    "Piscina / Área Gourmet",
    "Posição Solar / Vista",
    "Condomínio (R$/mês)",
    "IPTU Anual (R$)",
    # Mercado e Valores
    "Oferta/Transação",
    "Valor Total (R$)",
    "Valor Unitário (R$/m²)",
    "Origem_Dado",
    "Rastreio_Detetive",
]

COLUNAS_TEXTO_MAE = {
    "Endereço", "Complemento", "Bairro", "Cidade", "UF", "CEP",
    "Informante", "Telefone", "Link_Anuncio", "Tipologia", "Data_Coleta", "Origem_Dado", "Rastreio_Detetive",
}

# Mapeamento inteligente de sinônimos (Excel antigo, SisReN, SisDEA Web, Gemini IA) -> Coluna Canônica
SINONIMOS_PLANILHA_MAE = {
    "Habilitado": ["habilitado", "ativo", "usar_dado", "status_dado"],
    "Endereço": ["endereco", "endereço", "logradouro", "rua", "end"],
    "Complemento": ["complemento", "compl", "numero", "número", "bloco", "apto"],
    "Bairro": ["bairro", "setor_bairro"],
    "Cidade": ["cidade", "municipio", "município"],
    "UF": ["uf", "estado"],
    "CEP": ["cep"],
    "Informante": ["informante", "fonte", "imobiliaria", "imobiliária", "corretor"],
    "Telefone": ["telefone", "fone", "contato", "whatsapp", "celular"],
    "Link_Anuncio": ["link_anuncio", "link", "url", "site"],
    "Tipologia": ["tipologia", "tipo_imovel", "tipo imóvel", "tipo"],
    "Data_Coleta": ["data_coleta", "data", "data_pesquisa", "mes_ano"],
    "Latitude": ["latitude", "lat"],
    "Longitude": ["longitude", "lon", "lng", "long"],
    "Setor Urbano": ["setor urbano", "setor_urbano", "setor urb", "setor", "localizacao_setor"],
    "Renda Censitária (IBGE)": ["renda censitária (ibge)", "renda censitaria", "renda cens", "renda ibge", "renda_media", "renda"],
    "PGV Prefeitura": ["pgv prefeitura", "pgv", "valor venal", "planta generica"],
    "Distância ao Polo (m)": ["distância ao polo (m)", "distancia ao polo", "dist_polo", "distancia polo"],
    "Localização / Vocação": ["localização / vocação", "localizacao", "localização", "vocacao", "vocação"],
    "Infraestrutura Urbana": ["infraestrutura urbana", "infraestrutura", "infra urbana"],
    "Área Privativa (m²)": ["área privativa (m²)", "area privativa", "área privativa", "area priv", "area_privativa", "area util", "área útil"],
    "Área Total (m²)": ["área total (m²)", "area total", "área total", "area_total", "area construida", "área construída", "area_construida", "area"],
    "Área Terreno (m²)": ["área terreno (m²)", "area terreno", "área terreno", "area de te", "area de terreno", "area_terreno", "area lote", "área do terreno", "terreno"],
    "Testada / Frente (m)": ["testada / frente (m)", "testada", "frente", "frente (m)"],
    "Topografia": ["topografia", "relevo", "perfil terreno"],
    "Situação na Quadra": ["situação na quadra", "situacao na quadra", "esquina", "situacao quadra"],
    "Relação Terreno/Construção": ["relação terreno/construção", "relacao terreno/construcao", "relacao terreno/construca", "relacao te", "relacao_terreno", "terreno/construcao", "terreno/construca", "indice terreno"],
    "Padrão de Acabamento": ["padrão de acabamento", "padrao de acabamento", "padrao acabamento", "padrão acabamento", "padrao ac", "padrao_acabamento", "padrao", "padrão", "acabamento"],
    "Estado de Conservação": ["estado de conservação", "estado de conservacao", "estado conservacao", "estado conservação", "estado co", "estado_conservacao", "conservacao", "conservação", "foc"],
    "Idade Aparente": ["idade aparente", "idade_aparente", "idade"],
    "Nº de Pavimentos": ["nº de pavimentos", "numero de pavimentos", "pavimentos", "qtd pavimentos"],
    "Andar": ["andar", "pavimento"],
    "Elevador": ["elevador", "possui elevador", "tem elevador"],
    "Andar_Sem_Elevador": ["andar_sem_elevador", "andar sem elevador"],
    "Andar_Com_Elevador": ["andar_com_elevador", "andar com elevador"],
    "Dormitórios": ["dormitórios", "dormitorios", "dormitor", "quartos", "qtd quartos", "dorms"],
    "Suítes": ["suítes", "suites", "qtd suites"],
    "Banheiros": ["banheiros", "banhos", "wc", "bwc"],
    "Total Geral de Vagas": ["total geral de vagas", "vagas", "total_vagas", "garagem", "vagas garagem"],
    "Vagas Cobertas": ["vagas cobertas", "vagas_cobertas"],
    "Varanda": ["varanda", "sacada", "varanda gourmet"],
    "Infra Lazer": ["infra lazer", "infra_lazer", "lazer", "area de lazer", "área de lazer"],
    "Piscina / Área Gourmet": ["piscina / área gourmet", "piscina", "area gourmet", "área gourmet"],
    "Posição Solar / Vista": ["posição solar / vista", "posicao solar", "vista", "insolacao", "insolação"],
    "Condomínio (R$/mês)": ["condomínio (r$/mês)", "condominio", "condomínio", "valor condominio"],
    "IPTU Anual (R$)": ["iptu anual (r$)", "iptu", "valor iptu"],
    "Oferta/Transação": ["oferta/transação", "oferta/transacao", "tipo dado", "natureza", "evento", "transacao", "oferta"],
    "Valor Total (R$)": ["valor total (r$)", "valor total", "valor_total", "preco", "preço", "valor"],
    "Valor Unitário (R$/m²)": ["valor unitário (r$/m²)", "valor unitario", "valor unit", "valor_unitario", "vu", "r$/m2", "r$/m²"],
    "Origem_Dado": ["origem_dado", "origem", "origem dado"],
    "Rastreio_Detetive": ["rastreio_detetive", "rastreio", "observacao_origem", "confianca_dados"],
}


def _normalizar_num_ptbr(serie):
    """Converte strings numéricas no padrão PT-BR (ex: '3.002,78') para float."""
    if pd.api.types.is_numeric_dtype(serie):
        return pd.to_numeric(serie, errors="coerce")
    s = serie.astype(str).str.strip()
    tem_virg = s.str.contains(",", na=False)
    s_clean = s.where(~tem_virg, s.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    s_clean = s_clean.str.replace("R$", "", regex=False).str.replace(" ", "", regex=False)
    return pd.to_numeric(s_clean, errors="coerce")


def parse_moeda_ptbr(texto):
    """Converte string monetária PT-BR (ex: '312.000,00', 'R$ 460.000,00', '460.000', '460 mil') em float."""
    if texto is None:
        return 0.0, True
    s = str(texto).strip()
    if not s:
        return 0.0, True
    s_low = s.lower()
    mult = 1.0
    if "milh" in s_low:
        mult = 1_000_000.0
    elif re.search(r"\bmil\b", s_low):
        mult = 1_000.0

    num_str = re.sub(r"[^\d.,]", "", s)
    if not num_str:
        return 0.0, False

    try:
        if "," in num_str and "." in num_str:
            if num_str.rfind(",") > num_str.rfind("."):
                val = float(num_str.replace(".", "").replace(",", "."))
            else:
                val = float(num_str.replace(",", ""))
        elif "," in num_str:
            val = float(num_str.replace(",", "."))
        elif "." in num_str:
            parts = num_str.split(".")
            if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
                val = float("".join(parts))
            else:
                val = float(num_str)
        else:
            val = float(num_str)
        return round(val * mult, 2), True
    except Exception:
        return 0.0, False


def fmt_moeda_ptbr(val):
    """Formata float em moeda brasileira: R$ 312.000,00."""
    try:
        v = float(val or 0.0)
    except Exception:
        v = 0.0
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _extrair_texto_pdf_bytes(pdf_bytes, max_chars=25000):
    try:
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(pdf_bytes))
        partes = []
        for idx, page in enumerate(reader.pages):
            txt = page.extract_text() or ""
            if txt.strip():
                partes.append(f"--- Página {idx + 1} ---\n{txt.strip()}")
        out = "\n".join(partes)
        return out[:max_chars]
    except Exception:
        return ""


def _resumir_arquivo_calculo(nome, raw_bytes):
    """Lê arquivos de cálculo (.xlsx, .csv, .ren, .dea, .pdf, .txt, imagens) para auditoria imparcial."""
    ext = os.path.splitext(nome.lower())[1]
    resumo = ""
    df_lido = None
    midia = None  # (bytes, mime_type)

    if ext in (".xlsx", ".xls"):
        try:
            df_lido, abas, aba_usada = ler_planilha_mae(io.BytesIO(raw_bytes))
            cols = list(df_lido.columns)
            desc = []
            for c in cols[:15]:
                s_n = _normalizar_num_ptbr(df_lido[c])
                if s_n.notna().sum() >= 2:
                    desc.append(f"{c}: min={s_n.min():.2f}, med={s_n.median():.2f}, max={s_n.max():.2f}")
            amostra_csv = df_lido.head(35).to_csv(index=False)
            resumo = (
                f"[EXCEL DO CÁLCULO: {nome} | Abas: {abas} | Aba lida: {aba_usada} | {len(df_lido)} linhas]\n"
                f"Colunas: {cols}\nResumo numérico: {'; '.join(desc)}\n"
                f"Primeiras linhas:\n{amostra_csv[:8000]}"
            )
            # Se tiver abas Equacao_e_Resumo ou Coeficientes (planilha gerada pelo AvaliaPro), lê também
            xls_all = pd.ExcelFile(io.BytesIO(raw_bytes))
            for aba_extra in ("Equacao_e_Resumo", "Coeficientes"):
                if aba_extra in xls_all.sheet_names:
                    df_ex = pd.read_excel(xls_all, sheet_name=aba_extra)
                    resumo += f"\n--- Aba {aba_extra} ---\n{df_ex.to_csv(index=False)[:4000]}"
        except Exception as exc:
            resumo = f"[EXCEL {nome}: erro ao ler ({exc})]"

    elif ext == ".csv":
        try:
            df_lido = pd.read_csv(io.BytesIO(raw_bytes), sep=None, engine="python")
            resumo = f"[CSV DO CÁLCULO: {nome} | {len(df_lido)} linhas]\n{df_lido.head(35).to_csv(index=False)[:8000]}"
        except Exception as exc:
            resumo = f"[CSV {nome}: erro ao ler ({exc})]"

    elif ext in (".ren", ".dea", ".txt"):
        # Arquivos .ren (SisReN) e .dea (SisDEA) podem ser texto estruturado ou binário com strings legíveis
        try:
            txt_dec = raw_bytes.decode("utf-8", errors="ignore")
            if len(re.findall(r"[A-Za-zÀ-ÿ0-9]{3,}", txt_dec)) < 15:
                txt_dec = raw_bytes.decode("latin-1", errors="ignore")
            # Extrai linhas/trechos legíveis para evitar lixo binário
            linhas_leg = re.findall(r"[A-Za-zÀ-ÿ0-9.,:/;%$()_+\-*=\s]{6,}", txt_dec)
            conteudo_limpo = "\n".join([l.strip() for l in linhas_leg if l.strip()])[:12000]
            resumo = f"[ARQUIVO {ext.upper()} ({nome}) — conteúdo extraído]:\n{conteudo_limpo}"
        except Exception as exc:
            resumo = f"[ARQUIVO {nome}: não foi possível decodificar ({exc})]"

    elif ext == ".pdf":
        txt_pdf = _extrair_texto_pdf_bytes(raw_bytes, max_chars=12000)
        resumo = f"[PDF DO CÁLCULO: {nome}]\n{txt_pdf}"
        midia = (raw_bytes, "application/pdf")

    elif ext in (".png", ".jpg", ".jpeg", ".webp"):
        mime = "image/png" if ext == ".png" else ("image/webp" if ext == ".webp" else "image/jpeg")
        resumo = f"[IMAGEM/GRÁFICO DO CÁLCULO ANEXADO: {nome}]"
        midia = (raw_bytes, mime)

    return resumo, df_lido, midia


PERFIS_MODELO_GEMINI = {
    "🤖 Automático Híbrido (Pro p/ Análises & Revisões + Flash p/ Lotes)": {
        "profundo": "gemini-2.5-pro",
        "rapido": "gemini-2.5-flash",
    },
    "🧠 Máxima Inteligência (gemini-2.5-pro em tudo)": {
        "profundo": "gemini-2.5-pro",
        "rapido": "gemini-2.5-pro",
    },
    "⚡ Equilibrado Rápido (gemini-2.5-flash em tudo)": {
        "profundo": "gemini-2.5-flash",
        "rapido": "gemini-2.5-flash",
    },
    "🪶 Econômico (gemini-2.5-flash-lite)": {
        "profundo": "gemini-2.5-flash-lite",
        "rapido": "gemini-2.5-flash-lite",
    },
}


def _obter_cadeia_modelos_gemini(tipo_tarefa="profundo"):
    """Retorna lista ordenada de modelos Gemini com fallback seguro (evita erro 404 ou cota isolada)."""
    perfil = st.session_state.get(
        "perfil_modelo_gemini",
        "🤖 Automático Híbrido (Pro p/ Análises & Revisões + Flash p/ Lotes)",
    )
    cfg_p = PERFIS_MODELO_GEMINI.get(perfil) or list(PERFIS_MODELO_GEMINI.values())[0]
    primario = cfg_p.get(tipo_tarefa, "gemini-2.5-pro")
    fallback_ordem = [primario, "gemini-2.5-flash", "gemini-2.5-pro", "gemini-2.5-flash-lite", "gemini-3.5-flash-lite"]
    vistos = []
    for m in fallback_ordem:
        if m not in vistos:
            vistos.append(m)
    return vistos


def _chamar_gemini_inteligente(api_key, contents, tipo_tarefa="profundo", usar_web=True, temperature=0.2):
    """
    Executa chamada ao Gemini usando o perfil de inteligência escolhido na barra lateral,
    com fallback automático entre modelos caso algum esteja indisponível ou em 429.
    Retorna: (resp, modelo_usado, usou_web_ok, aviso)
    """
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    cadeia = _obter_cadeia_modelos_gemini(tipo_tarefa=tipo_tarefa)
    ultimo_erro = None

    if usar_web:
        for mod in cadeia:
            try:
                cfg = types.GenerateContentConfig(
                    tools=[types.Tool(google_search=types.GoogleSearch())],
                    temperature=temperature,
                )
                resp = client.models.generate_content(model=mod, contents=contents, config=cfg)
                return resp, mod, True, ""
            except Exception as exc:
                ultimo_erro = exc
                err_s = str(exc).lower()
                # Se for erro de chave inválida, não adianta tentar outros modelos
                if "api_key_invalid" in err_s or "api key not valid" in err_s:
                    raise

    # Fallback sem Google Search (se busca web falhou em todos os modelos ou não foi solicitada)
    for mod in cadeia:
        try:
            cfg = types.GenerateContentConfig(temperature=temperature)
            resp = client.models.generate_content(model=mod, contents=contents, config=cfg)
            aviso = (
                f"Busca Google Search indisponível ({ultimo_erro}); resposta gerada com `{mod}` sem pesquisa web."
                if usar_web and ultimo_erro
                else ""
            )
            return resp, mod, False, aviso
        except Exception as exc:
            ultimo_erro = exc

    raise RuntimeError(f"Falha ao consultar Gemini ({ultimo_erro})")


def _extrair_json_bloco(texto):
    """Extrai o último bloco ```json ... ``` de uma resposta textual da IA."""
    if not texto:
        return {}
    matches = re.findall(r"```json\s*(\{.*?\})\s*```", texto, flags=re.DOTALL | re.IGNORECASE)
    if matches:
        for m in reversed(matches):
            try:
                return json.loads(m)
            except Exception:
                continue
    return {}


def analisar_revisao_imparcial(
    api_key,
    laudo_bytes,
    laudo_nome,
    valor_pleiteado,
    texto_cliente="",
    carta_cliente_bytes=None,
    carta_cliente_nome="",
    links_amostras_cliente="",
    fotos_cliente=None,
    resumos_calculo=None,
    midias_calculo=None,
):
    """
    Realiza auditoria imparcial (sem viés para a empresa ou cliente) de pedido de contestação de valor
    com varredura ativa na internet (Google Search Grounding) via Gemini.
    """
    from google.genai import types

    texto_laudo = _extrair_texto_pdf_bytes(laudo_bytes, max_chars=20000)
    texto_carta = _extrair_texto_pdf_bytes(carta_cliente_bytes, max_chars=10000) if carta_cliente_bytes else ""

    prompt_sistema = f"""
Você é um Perito Auditor Independente especialista em Engenharia de Avaliações (ABNT NBR 14.653-1 e NBR 14.653-2, SisReN, SisDEA e normativos da Caixa Econômica Federal).

SUA MISSÃO: Analisar de forma ESTRITAMENTE IMPARCIAL (sem nenhum viés para a empresa avaliadora e sem viés para o cliente) um pedido de REVISÃO / CONTESTAÇÃO DE VALOR de imóvel.

REGRAS OBRIGATÓRIAS:
1. IMPARCIALIDADE ABSOLUTA: Se a empresa avaliadora errou (subavaliou, desconsiderou benfeitorias/padrão/área/localização, usou amostras defasadas, teve falhas estatísticas no modelo ou deixou de captar o valor real de mercado), aponte com clareza técnica e dê o pedido como PROCEDENTE ou PARCIALMENTE PROCEDENTE. Se o laudo original está tecnicamente sólido e aderente ao mercado e o valor pleiteado está acima da realidade, dê como IMPROCEDENTE e fundamente com rigor.
2. VARREDURA OBRIGATÓRIA NA INTERNET: Mesmo que o cliente não tenha enviado amostras, ou que as amostras/links do cliente sejam incompletos, sem endereço ou inadequados, NUNCA descarte o pedido apenas por falha nos dados do cliente. Use a ferramenta de busca na internet (Google Search) para pesquisar ativamente anúncios atuais em imobiliárias locais, portais (ZAP, VivaReal, OLX, Imovelweb, Chaves na Mão, sites de imobiliárias da cidade), além de referências de cartório/ITBI/mercado na mesma cidade, bairro e tipologia do imóvel avaliando.
3. AUDITORIA DO CÁLCULO (quando enviado): Analise o Excel, arquivos .ren/.dea, relatórios ou gráficos (micronumerosidade 3*(k+1), significância <= 10%/20%/30%, FIV < 5, R², amplitude IC 80%, campo de arbítrio ±15%, aderência das variáveis, amostras desabilitadas ou defasadas).
4. ANÁLISE DAS AMOSTRAS DO CLIENTE (quando enviadas): Verifique comparabilidade (bairro, tipologia, área, padrão, conservação, oferta vs. transação / fator de elasticidade de oferta ~5% a 10%).

VALOR PLEITEADO PELO CLIENTE: {fmt_moeda_ptbr(valor_pleiteado)} (R$ {valor_pleiteado:.2f})

ESTRUTURA OBRIGATÓRIA DA RESPOSTA EM MARKDOWN:
## 1. Veredito Técnico Imparcial
Informe claramente: **PROCEDENTE**, **PARCIALMENTE PROCEDENTE** ou **IMPROCEDENTE**, acompanhado de um resumo executivo comparando Valor do Laudo Original vs. Valor Pleiteado vs. Faixa de Mercado Apurada (R$/m² e R$ total).

## 2. Auditoria do Laudo e do Cálculo Original
Análise crítica imparcial do laudo enviado (e dos arquivos de cálculo/gráficos, se anexados). Aponte acertos e eventuais fragilidades técnicas.

## 3. Análise da Justificativa e Amostras do Cliente
Avalie os argumentos e links/amostras enviados pelo cliente (ou registre caso não tenham sido enviados).

## 4. Varredura Independente de Mercado (Imobiliárias, Portais e Referências)
Liste os imóveis comparáveis encontrados na sua pesquisa web (em tabela Markdown com Endereço/Bairro, Tipologia, Área m², Valor Total, R$/m² e Fonte/Imobiliária) e explique como eles posicionam o imóvel avaliando.

## 5. Justificativa Técnica Fundamentada (Pronta para Resposta)
Texto objetivo, técnico e imparcial justificando a procedência ou improcedência do pedido.

## 6. Indicações Técnicas para Novo Cálculo (se Procedente ou Parcialmente Procedente)
Liste exatamente quais variáveis ajustar, quais dados do cliente aproveitar e quais novos dados da varredura incluir (ou, se Improcedente, indique eventuais pontos de defesa do laudo original).

AO FINAL DA RESPOSTA, inclua OBRIGATORIAMENTE um bloco JSON válido delimitado por ```json e ``` seguindo exatamente este esquema (para permitir carregar os dados em um novo cálculo com 1 clique):
```json
{{
  "veredito": "PROCEDENTE | PARCIALMENTE PROCEDENTE | IMPROCEDENTE",
  "valor_laudo_original": 0.0,
  "valor_mercado_estimado_min": 0.0,
  "valor_mercado_estimado_max": 0.0,
  "imovel": {{
    "endereco": "",
    "cidade": "",
    "bairro": "",
    "tipologia": "Casa | Apto | Lote | Comercial",
    "area_principal": 0.0
  }},
  "amostras_sugeridas": [
    {{
      "Endereço": "",
      "Complemento": "",
      "Bairro": "",
      "Informante": "",
      "Telefone": "",
      "Área Total (m²)": 0.0,
      "Área Terreno (m²)": 0.0,
      "Padrão de Acabamento": 4,
      "Estado de Conservação": 5,
      "Valor Total (R$)": 0.0,
      "Valor Unitário (R$/m²)": 0.0,
      "Origem_Dado": "Revisão - Cliente ou Varredura Web"
    }}
  ]
}}
```
"""

    conteudos = [prompt_sistema]

    # Laudo original (texto + PDF multimodal)
    if texto_laudo:
        conteudos.append(f"=== TEXTO EXTRAÍDO DO LAUDO ORIGINAL ({laudo_nome}) ===\n{texto_laudo}")
    if laudo_bytes:
        conteudos.append(types.Part.from_bytes(data=laudo_bytes, mime_type="application/pdf"))

    # Texto e carta do cliente (opcionais)
    if texto_cliente and texto_cliente.strip():
        conteudos.append(f"=== JUSTIFICATIVA / TEXTO DO CLIENTE ===\n{texto_cliente.strip()}")
    if carta_cliente_bytes:
        if texto_carta:
            conteudos.append(f"=== CARTA DE CONTESTAÇÃO ANEXADA ({carta_cliente_nome}) ===\n{texto_carta}")
        if carta_cliente_nome.lower().endswith(".pdf"):
            conteudos.append(types.Part.from_bytes(data=carta_cliente_bytes, mime_type="application/pdf"))

    # Links e amostras do cliente (opcionais)
    if links_amostras_cliente and links_amostras_cliente.strip():
        conteudos.append(f"=== LINKS E AMOSTRAS ENVIADOS PELO CLIENTE ===\n{links_amostras_cliente.strip()}")
    for f_bytes, f_mime in (fotos_cliente or []):
        conteudos.append(types.Part.from_bytes(data=f_bytes, mime_type=f_mime))

    # Resumos e mídias dos arquivos de cálculo (Excel, .ren, .dea, gráficos, PDFs)
    if resumos_calculo:
        conteudos.append("=== ARQUIVOS DO CÁLCULO ORIGINAL (SISREN / SISDEA / EXCEL) ===\n" + "\n\n".join(resumos_calculo))
    for m_bytes, m_mime in (midias_calculo or [])[:8]:
        conteudos.append(types.Part.from_bytes(data=m_bytes, mime_type=m_mime))

    resp, _mod_rev, usou_web, aviso_web = _chamar_gemini_inteligente(
        api_key=api_key,
        contents=conteudos,
        tipo_tarefa="profundo",
        usar_web=True,
        temperature=0.2,
    )

    texto_resp = getattr(resp, "text", "") or ""

    # Extrai fontes reais do Google Search Grounding (se houver)
    fontes_web = []
    try:
        cand = resp.candidates[0]
        gm = getattr(cand, "grounding_metadata", None)
        chunks = getattr(gm, "grounding_chunks", None) or []
        vistos = set()
        for ch in chunks:
            web = getattr(ch, "web", None)
            if web:
                uri = getattr(web, "uri", "")
                title = getattr(web, "title", "") or uri
                if uri and uri not in vistos:
                    vistos.add(uri)
                    fontes_web.append({"titulo": title, "url": uri})
    except Exception:
        pass

    dados_json = _extrair_json_bloco(texto_resp)
    # Remove o bloco JSON cru do parecer exibido para ficar limpo na tela
    texto_limpo = re.sub(r"```json\s*\{.*?\}\s*```", "", texto_resp, flags=re.DOTALL | re.IGNORECASE).strip()

    return {
        "parecer_md": texto_limpo,
        "dados_json": dados_json,
        "fontes_web": fontes_web,
        "usou_web": usou_web,
        "aviso_web": aviso_web,
    }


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
    # Se Setor Urbano estiver em modo "Por Cidade", exibe o nome da cidade correspondente
    if "SETOR" in nome_up and st.session_state.get("modo_setor_urbano") == "Por Cidade":
        mapa_cid_s = st.session_state.get("mapa_setor_cidades") or {}
        cids_match = [c_k for c_k, v_k in mapa_cid_s.items() if abs(float(v_k) - float(valor)) < 1e-6]
        if cids_match:
            return f"{nome_var} {val_fmt} ({' / '.join(cids_match)})"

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


def _norm_colname(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"^[\*\s]+", "", s)
    return re.sub(r"\s+", " ", s.lower().strip())


def _parse_bool_habilitado(serie):
    """Converte coluna Habilitado (bool, 0/1, '*' ou DESABILITADO) para série booleana limpa."""
    def _conv(v):
        if pd.isna(v):
            return True
        if isinstance(v, (bool, np.bool_)):
            return bool(v)
        s = str(v).strip().lower()
        if s in ("", "nan", "none", "true", "1", "sim", "s", "habilitado", "ok", "ativo"):
            return True
        if "*" in s or s in ("false", "0", "nao", "não", "n", "desabilitado", "inativo"):
            return False
        return True
    return serie.apply(_conv).astype(bool)


def padronizar_para_planilha_mae(df_in, cidade_default="", tipologia_default="", origem_default=""):
    """
    Converte qualquer DataFrame (Excel do avaliador, SisReN, SisDEA, PDF ou Anúncio)
    para o esquema completo da Planilha-Mãe Padrão Universal, preservando todas as colunas
    e calculando automaticamente campos deriváveis (Valor Unitário, Valor Total, Relação Terreno/Construção, etc.).
    """
    if df_in is None:
        return pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO)

    df = df_in.copy()
    if len(df) == 0:
        return pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO)

    # Mapa reverso sinônimo -> coluna canônica
    rev_map = {}
    for canon, syns in SINONIMOS_PLANILHA_MAE.items():
        rev_map[_norm_colname(canon)] = canon
        for sy in syns:
            rev_map[_norm_colname(sy)] = canon

    df_out = pd.DataFrame(index=df.index)
    for c in COLUNAS_PLANILHA_MAE_PADRAO:
        if c == "Habilitado":
            df_out[c] = True
        else:
            df_out[c] = np.nan if c not in COLUNAS_TEXTO_MAE else ""

    rev_sorted = sorted(rev_map.items(), key=lambda kv: len(kv[0]), reverse=True)
    extras = []
    for col_orig in df.columns:
        cn = _norm_colname(col_orig)
        canon = rev_map.get(cn)
        if canon is None:
            # Substring controlada priorizando correspondência mais longa (evita 'estado' capturar 'estado conservacao')
            for k_syn, k_can in rev_sorted:
                if len(k_syn) >= 5 and k_syn != "estado" and k_syn in cn:
                    canon = k_can
                    break
        if canon is not None:
            serie_orig = df[col_orig]
            if canon == "Habilitado":
                df_out[canon] = _parse_bool_habilitado(serie_orig).values
            elif canon in COLUNAS_TEXTO_MAE:
                atual = df_out[canon].astype(str).str.strip()
                novo = serie_orig.fillna("").astype(str).str.strip()
                df_out[canon] = np.where(atual.isin(["", "nan", "None"]), novo, atual)
            else:
                num_orig = _normalizar_num_ptbr(serie_orig)
                df_out[canon] = pd.to_numeric(df_out[canon], errors="coerce").fillna(num_orig)
        else:
            extras.append(col_orig)
            df_out[col_orig] = df[col_orig].values

    # Preenche defaults de cidade, tipologia e origem apenas onde está vazio
    if cidade_default:
        c_atual = df_out["Cidade"].astype(str).str.strip()
        df_out["Cidade"] = np.where(c_atual.isin(["", "nan", "None"]), cidade_default, c_atual)
    if tipologia_default:
        t_atual = df_out["Tipologia"].astype(str).str.strip()
        df_out["Tipologia"] = np.where(t_atual.isin(["", "nan", "None"]), tipologia_default, t_atual)
    if origem_default:
        o_atual = df_out["Origem_Dado"].astype(str).str.strip()
        df_out["Origem_Dado"] = np.where(o_atual.isin(["", "nan", "None"]), origem_default, o_atual)

    # Recálculos determinísticos (nunca sobrescrevem valor já existente)
    area_ref = (
        pd.to_numeric(df_out["Área Privativa (m²)"], errors="coerce")
        .fillna(pd.to_numeric(df_out["Área Total (m²)"], errors="coerce"))
        .fillna(pd.to_numeric(df_out["Área Terreno (m²)"], errors="coerce"))
    )
    vt = pd.to_numeric(df_out["Valor Total (R$)"], errors="coerce")
    vu = pd.to_numeric(df_out["Valor Unitário (R$/m²)"], errors="coerce")

    df_out["Valor Unitário (R$/m²)"] = vu.fillna((vt / area_ref.replace(0, np.nan)).round(2))
    df_out["Valor Total (R$)"] = vt.fillna((df_out["Valor Unitário (R$/m²)"] * area_ref).round(2))

    ar_terr = pd.to_numeric(df_out["Área Terreno (m²)"], errors="coerce")
    ar_const = pd.to_numeric(df_out["Área Total (m²)"], errors="coerce").fillna(pd.to_numeric(df_out["Área Privativa (m²)"], errors="coerce"))
    rel_tc = pd.to_numeric(df_out["Relação Terreno/Construção"], errors="coerce")
    df_out["Relação Terreno/Construção"] = rel_tc.fillna((ar_terr / ar_const.replace(0, np.nan)).round(4))

    # Regra automática de Elevador e Andar (Andar_Sem_Elevador / Andar_Com_Elevador)
    andar = pd.to_numeric(df_out["Andar"], errors="coerce")
    elev = pd.to_numeric(df_out["Elevador"], errors="coerce")
    pavs = pd.to_numeric(df_out["Nº de Pavimentos"], errors="coerce")
    uf_s = df_out["UF"].astype(str).str.upper().str.strip()
    lim_elev = np.where(uf_s == "RJ", 5, 4)
    elev = elev.fillna(pd.Series(np.where(pavs.notna(), np.where(pavs > lim_elev, 1.0, 0.0), np.nan), index=df_out.index))
    df_out["Elevador"] = elev
    df_out["Andar_Sem_Elevador"] = pd.to_numeric(df_out["Andar_Sem_Elevador"], errors="coerce").fillna(
        pd.Series(np.where((andar.notna()) & (elev == 0), andar, np.nan), index=df_out.index)
    )
    df_out["Andar_Com_Elevador"] = pd.to_numeric(df_out["Andar_Com_Elevador"], errors="coerce").fillna(
        pd.Series(np.where((andar.notna()) & (elev == 1), andar, np.nan), index=df_out.index)
    )

    cols_finais = COLUNAS_PLANILHA_MAE_PADRAO + extras
    return df_out[cols_finais].reset_index(drop=True)


def gerar_template_planilha_mae_bytes():
    """Gera um Excel modelo vazio já com todas as colunas da Planilha-Mãe Padrão Universal."""
    df_vazio = pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_vazio.to_excel(writer, sheet_name="Planilha_Mae_Padrao", index=False)
    return buf.getvalue()


def buscar_novos_dados_web(
    api_key,
    cidade,
    bairro="",
    tipologia="Casa",
    area_ref=100.0,
    qtd_desejada=10,
    regiao="",
):
    """
    Faz varredura ativa na internet (Gemini + Google Search Grounding) buscando anúncios reais
    de imóveis comparáveis na cidade/bairro/tipologia e devolve DataFrame já na Planilha-Mãe Padrão.
    """
    from google.genai import types

    local_str = ", ".join([x for x in [bairro, regiao, cidade] if str(x or "").strip()])
    prompt_busca = f"""
Você é um Engenheiro de Avaliações (ABNT NBR 14.653-2, SisReN / SisDEA).
Use a ferramenta de busca na internet (Google Search) para localizar até {int(qtd_desejada)} anúncios reais e atuais de imóveis à venda comparáveis para pesquisa de mercado.

ALVO DA PESQUISA:
- Tipologia: {tipologia}
- Localização: {local_str or cidade}
- Área de referência do imóvel avaliando: ~{float(area_ref or 100.0):.0f} m²

REGRAS ESTRITAS:
1. Pesquise em imobiliárias locais, ZAP Imóveis, VivaReal, OLX, Imovelweb, Chaves na Mão e portais regionais.
2. Retorne APENAS imóveis reais encontrados na busca com preço (Valor Total ou Valor Unitário) e área informados.
3. Preencha o máximo de campos reais disponíveis do anúncio (Endereço/rua, Bairro, Informante/imobiliária, Telefone, Link_Anuncio, Áreas, Dormitórios, Suítes, Banheiros, Vagas, Condomínio, IPTU).
4. Para escalas CAIXA quando inferíveis pelas características do anúncio:
   - Padrão de Acabamento: 1 a 7 (4=Normal, 5=Normal/Alto, 6=Alto)
   - Estado de Conservação: 1 a 6 (5=Bom, 6=Novo/Reformado)
   - Setor Urbano: 1 a 5 (3=Médio Consolidado)
   - Oferta/Transação: 0 (Oferta)
5. Se algum campo não estiver no anúncio, deixe `null` (não invente).

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ``` no formato:
```json
{{
  "amostras": [
    {{
      "Endereço": "Rua Exemplo, 120",
      "Complemento": "",
      "Bairro": "{bairro}",
      "Cidade": "{cidade}",
      "Informante": "Nome da Imobiliária ou Portal",
      "Telefone": "",
      "Link_Anuncio": "https://...",
      "Tipologia": "{tipologia}",
      "Área Privativa (m²)": 100.0,
      "Área Total (m²)": 100.0,
      "Área Terreno (m²)": null,
      "Dormitórios": 3,
      "Suítes": 1,
      "Banheiros": 2,
      "Total Geral de Vagas": 2,
      "Padrão de Acabamento": 4,
      "Estado de Conservação": 5,
      "Setor Urbano": 3,
      "Oferta/Transação": 0,
      "Valor Total (R$)": 450000.0,
      "Valor Unitário (R$/m²)": 4500.0
    }}
  ]
}}
```
"""

    try:
        resp, _mod_b, usou_web, aviso_web = _chamar_gemini_inteligente(
            api_key=api_key,
            contents=prompt_busca,
            tipo_tarefa="profundo",
            usar_web=True,
            temperature=0.15,
        )
    except Exception as exc_s:
        return pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO), [], False, f"Busca Google Search indisponível nesta chave ({exc_s})."

    texto_resp = getattr(resp, "text", "") or ""
    dados_json = _extrair_json_bloco(texto_resp)
    amostras = dados_json.get("amostras") or []

    # Extrai fontes reais do Google Search Grounding
    fontes_web = []
    try:
        cand = resp.candidates[0]
        gm = getattr(cand, "grounding_metadata", None)
        chunks = getattr(gm, "grounding_chunks", None) or []
        vistos = set()
        for ch in chunks:
            web = getattr(ch, "web", None)
            if web:
                uri = getattr(web, "uri", "")
                title = getattr(web, "title", "") or uri
                if uri and uri not in vistos:
                    vistos.add(uri)
                    fontes_web.append({"titulo": title, "url": uri})
    except Exception:
        pass

    if not amostras:
        return pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO), fontes_web, usou_web, aviso_web

    df_novos = padronizar_para_planilha_mae(
        pd.DataFrame(amostras),
        cidade_default=str(cidade or ""),
        tipologia_default=str(tipologia or "Casa"),
        origem_default="Busca Automática Web",
    )
    # Filtra apenas registros que tenham Valor Unitário ou Valor Total válido
    vu_ok = pd.to_numeric(df_novos["Valor Unitário (R$/m²)"], errors="coerce").gt(0)
    vt_ok = pd.to_numeric(df_novos["Valor Total (R$)"], errors="coerce").gt(0)
    df_novos = df_novos[vu_ok | vt_ok].reset_index(drop=True)

    return df_novos, fontes_web, usou_web, aviso_web


def _norm_cmp_texto(s):
    """Normaliza cidade/tipologia para comparação segura (remove acentos, UF '- MG' e espaços extras)."""
    t = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode("ascii")
    t = re.sub(r"\s*[-/]\s*[a-z]{2}$", "", t.lower().strip())
    return re.sub(r"\s+", " ", t).strip()


def _canon_tipologia(s):
    t = _norm_cmp_texto(s)
    if any(k in t for k in ("apto", "apart", "cobertura", "flat", "kitnet", "studio")):
        return "Apto"
    if any(k in t for k in ("lote", "terr", "gleba")):
        return "Lote"
    if any(k in t for k in ("comerc", "sala", "loja", "galp", "ponto", "predio")):
        return "Comercial"
    if any(k in t for k in ("casa", "sobrado", "geminad", "resid")):
        return "Casa"
    return "Casa"


def _append_rastreio(atual, novo_trecho):
    a = str(atual or "").strip()
    if a.lower() in ("nan", "none"):
        a = ""
    if not novo_trecho:
        return a
    if not a:
        return novo_trecho
    if novo_trecho in a:
        return a
    return f"{a} | {novo_trecho}"


def _norm_cidade_setor(cidade):
    """Normaliza nome de cidade para cruzamento da tabela de Setor Urbano (inclui abreviações como Cel. Fabriciano)."""
    t = _norm_cmp_texto(cidade)
    t = re.sub(r"\bcel\.?\b", "coronel", t)
    t = re.sub(r"\bbh\b", "belo horizonte", t)
    t = re.sub(r"\brj\b", "rio de janeiro", t)
    return re.sub(r"\s+", " ", t).strip()


def _norm_bairro_setor(bairro):
    """
    Normaliza nome de bairro preservando qualificadores distintivos (II, Paraíso, Residencial, Expansão)
    enquanto unifica grafias equivalentes (Bethânia/Betania, Jardin/Jardim, Res./Residencial, Caravela/Caravelas).
    """
    t = unicodedata.normalize("NFKD", str(bairro or "")).encode("ascii", "ignore").decode("ascii").lower().strip()
    t = re.sub(r"\.{2,}", "", t)
    t = re.sub(r"[.,;/\-]+", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    if not t or t in ("nan", "none"):
        return ""
    t = re.sub(r"^bairro\s+", "", t)
    t = re.sub(r"\bres\b", "residencial", t)
    t = re.sub(r"\bpq\b", "parque", t)
    t = re.sub(r"\bjd\b", "jardim", t)
    t = re.sub(r"\bjardin\b", "jardim", t)
    t = re.sub(r"\bbethania\b", "betania", t)
    t = re.sub(r"\bcaravelas\b", "caravela", t)
    t = re.sub(r"\bpar\b$", "paraiso", t)
    t = re.sub(r"\b2\b", "ii", t)
    t = re.sub(r"\b3\b", "iii", t)
    return re.sub(r"\s+", " ", t).strip()


def obter_tabela_setor_padrao_df():
    """Retorna DataFrame inicial com a tabela oficial de Setor Urbano por Bairro."""
    return pd.DataFrame(TABELA_SETOR_URBANO_SEMENTE)


def importar_excel_setor_urbano(file_or_bytes):
    """
    Importa planilha de Setor Urbano por Bairro em qualquer um dos 2 formatos:
      A) Formato oficial por abas (ex.: 'Setor Urbano Cidades Vale do Aço.xlsx', com colunas Setor + Bairros Classificados);
      B) Formato plano (colunas Cidade, Bairro, Setor, Nivel, Origem).
    """
    xls = pd.ExcelFile(file_or_bytes)
    registros = []
    for sh in xls.sheet_names:
        df_sh = pd.read_excel(xls, sheet_name=sh)
        df_sh.columns = [str(c).strip() for c in df_sh.columns]

        col_cid = next((c for c in df_sh.columns if "cidade" in c.lower() or "municip" in c.lower()), None)
        col_bai_list = next((c for c in df_sh.columns if "bairros" in c.lower() or "classificad" in c.lower()), None)
        col_bai_one = next((c for c in df_sh.columns if c.lower() == "bairro"), None)
        col_set = next((c for c in df_sh.columns if "setor" in c.lower()), None)
        col_niv = next((c for c in df_sh.columns if "nivel" in _norm_colname(c)), None)
        col_ori = next((c for c in df_sh.columns if "origem" in c.lower()), None)

        if not col_set:
            continue

        if col_bai_one and col_cid:
            for _, r in df_sh.iterrows():
                b_txt = str(r.get(col_bai_one) or "").strip()
                c_txt = str(r.get(col_cid) or "").strip()
                s_val = _parse_float_seguro(r.get(col_set))
                if not b_txt or b_txt.lower() in ("nan", "none") or s_val is None:
                    continue
                s_int = max(1, min(5, int(round(s_val))))
                niv = str(r.get(col_niv) or ESCALA_SETOR_URBANO_CRITERIOS[s_int][0]).strip()
                ori = str(r.get(col_ori) or "Tabela Salva").strip()
                registros.append({"Cidade": c_txt, "Bairro": b_txt, "Setor": s_int, "Nivel": niv, "Origem": ori})
        elif col_bai_list:
            cid_nome = sh.strip()
            if _norm_cidade_setor(cid_nome) == "coronel fabriciano":
                cid_nome = "Coronel Fabriciano"
            elif _norm_cidade_setor(cid_nome) == "santana do paraiso":
                cid_nome = "Santana do Paraíso"
            for _, r in df_sh.iterrows():
                s_val = _parse_float_seguro(r.get(col_set))
                b_raw = str(r.get(col_bai_list) or "").strip()
                if s_val is None or not b_raw or b_raw.lower() in ("nan", "none") or b_raw.startswith("("):
                    continue
                s_int = max(1, min(5, int(round(s_val))))
                niv = str(r.get(col_niv) or ESCALA_SETOR_URBANO_CRITERIOS[s_int][0]).strip()
                for b_item in re.split(r"[,;]+", b_raw):
                    b_clean = b_item.strip()
                    if b_clean and not b_clean.startswith("("):
                        registros.append({
                            "Cidade": cid_nome,
                            "Bairro": b_clean,
                            "Setor": s_int,
                            "Nivel": niv,
                            "Origem": "Planilha Oficial",
                        })

    if not registros:
        return pd.DataFrame(columns=["Cidade", "Bairro", "Setor", "Nivel", "Origem"])
    return _mesclar_tabelas_setor(pd.DataFrame(registros), pd.DataFrame(columns=["Cidade", "Bairro", "Setor", "Nivel", "Origem"]))


def _mesclar_tabelas_setor(df_atual, df_novos):
    """Mescla duas tabelas de Setor Urbano por (Cidade normalizada, Bairro normalizado), prevalecendo o mais recente."""
    cols = ["Cidade", "Bairro", "Setor", "Nivel", "Origem"]
    partes = []
    for d in (df_atual, df_novos):
        if d is not None and len(d) > 0:
            p = d.copy()
            for c in cols:
                if c not in p.columns:
                    p[c] = ""
            partes.append(p[cols])
    if not partes:
        return pd.DataFrame(columns=cols)
    df_all = pd.concat(partes, ignore_index=True)
    df_all["Setor"] = pd.to_numeric(df_all["Setor"], errors="coerce")
    df_all = df_all[df_all["Setor"].notna() & df_all["Bairro"].astype(str).str.strip().ne("")].copy()
    df_all["Setor"] = df_all["Setor"].round().clip(1, 5).astype(int)
    df_all["Nivel"] = df_all["Setor"].map(lambda s: ESCALA_SETOR_URBANO_CRITERIOS.get(int(s), ("Médio", ""))[0])
    df_all["_kc"] = df_all["Cidade"].apply(_norm_cidade_setor)
    df_all["_kb"] = df_all["Bairro"].apply(_norm_bairro_setor)
    df_all = df_all.drop_duplicates(subset=["_kc", "_kb"], keep="last").drop(columns=["_kc", "_kb"])
    return df_all.sort_values(["Cidade", "Setor", "Bairro"], ascending=[True, False, True]).reset_index(drop=True)


def buscar_setor_bairro_na_tabela(df_tabela, cidade, bairro):
    """
    Procura o Setor Urbano (1 a 5) de um bairro na tabela oficial/salva.
    Respeita rigorosamente qualificadores distintivos (ex.: 'Jardim Vitória II' != 'Jardim Vitória',
    'Res. Bom Pastor' != 'Bom Pastor', 'Res. Bethânia Paraíso' != 'Res. Bethânia').
    """
    if df_tabela is None or len(df_tabela) == 0:
        return None, ""
    bn = _norm_bairro_setor(bairro)
    if not bn:
        return None, ""
    cn = _norm_cidade_setor(cidade)

    if cn:
        sub = df_tabela[df_tabela["Cidade"].apply(_norm_cidade_setor) == cn]
        if len(sub) == 0:
            sub = df_tabela
    else:
        sub = df_tabela

    # 1) Correspondência exata após normalização
    for _, row in sub.iterrows():
        if _norm_bairro_setor(row["Bairro"]) == bn:
            return int(row["Setor"]), str(row["Bairro"])

    # 2) Correspondência fuzzy segura (tolera erro de digitação ou truncamento sem confundir qualificadores)
    from difflib import SequenceMatcher
    quals = {"ii", "iii", "iv", "residencial", "expansao", "paraiso"}
    toks_b = set(bn.split())
    quals_b = toks_b & quals

    melhor = None
    for _, row in sub.iterrows():
        ref_n = _norm_bairro_setor(row["Bairro"])
        if not ref_n:
            continue
        toks_r = set(ref_n.split())
        quals_r = toks_r & quals
        if quals_b != quals_r:
            if not (len(bn) >= 12 and ref_n.startswith(bn)):
                continue
        if len(bn) >= 10 and ref_n.startswith(bn):
            ratio = 0.96
        else:
            ratio = SequenceMatcher(None, bn, ref_n).ratio()
        if ratio >= 0.86 and (melhor is None or ratio > melhor[0]):
            melhor = (ratio, int(row["Setor"]), str(row["Bairro"]))

    if melhor is not None:
        return melhor[1], melhor[2]
    return None, ""


def classificar_bairros_desconhecidos_ia(api_key, cidade, bairros_novos, df_tabela_ref):
    """
    Usa o Gemini + Google Search para classificar bairros que ainda NÃO estão na tabela oficial
    seguindo exatamente a escala 1 a 5 (Alto, Médio-Alto, Médio, Médio-Baixo, Baixo) calibrada
    pelos bairros já classificados na mesma cidade.
    """
    if not api_key or not bairros_novos:
        return []

    cn = _norm_cidade_setor(cidade)
    sub_ref = df_tabela_ref[df_tabela_ref["Cidade"].apply(_norm_cidade_setor) == cn] if (df_tabela_ref is not None and len(df_tabela_ref) > 0 and cn) else pd.DataFrame()
    ancoras_txt = ""
    if len(sub_ref) > 0:
        linhas_a = [f"  - Setor {int(r['Setor'])} ({r['Nivel']}): {r['Bairro']}" for _, r in sub_ref.iterrows()]
        ancoras_txt = "BAIRROS JÁ CLASSIFICADOS NESTA CIDADE (USE COMO CALIBRAÇÃO):\n" + "\n".join(linhas_a)

    prompt_set = f"""
Você é um Engenheiro de Avaliações (ABNT NBR 14.653-2 / CAIXA).
Classifique os bairros abaixo da cidade de **{cidade or 'cidade informada'}** na escala oficial de **Setor Urbano (1 a 5)**, atribuindo **UM ÚNICO SETOR POR BAIRRO** (todo o bairro recebe o mesmo índice):

ESCALA OFICIAL OBRIGATÓRIA:
- `5` (Alto): Polos econômicos, alto padrão, comércio em expansão, total autonomia, excelente infraestrutura e serviços.
- `4` (Médio-Alto): Alto padrão residencial ou eixos de forte comércio local/logístico, adensamento urbano, alta autonomia, acesso estratégico.
- `3` (Médio): Bairros tradicionais e consolidados, estrutura consolidada, comércio de conveniência, predominância residencial.
- `2` (Médio-Baixo): Loteamentos, expansões recentes ou áreas periféricas, infraestrutura básica, perfil bairro-dormitório com dependência comercial.
- `1` (Baixo): Áreas com vulnerabilidade social/urbana severa, ocupações irregulares ou déficit de saneamento básico e equipamentos.

{ancoras_txt}

BAIRROS PARA CLASSIFICAR AGORA (use busca web/conhecimento urbano local para diferenciar corretamente cada bairro):
{json.dumps(bairros_novos, ensure_ascii=False)}

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "classificacoes": [
    {{"Bairro": "Nome exato do bairro", "Setor": 3, "Justificativa": "Resumo curto do perfil urbano"}}
  ]
}}
```
"""
    try:
        resp, _, _, _ = _chamar_gemini_inteligente(
            api_key=api_key,
            contents=prompt_set,
            tipo_tarefa="profundo",
            usar_web=True,
            temperature=0.1,
        )
        dados = _extrair_json_bloco(getattr(resp, "text", "") or "")
        out = []
        for it in (dados.get("classificacoes") or []):
            b_n = str(it.get("Bairro") or "").strip()
            s_v = _parse_float_seguro(it.get("Setor"))
            if b_n and s_v is not None:
                s_i = max(1, min(5, int(round(s_v))))
                out.append({
                    "Cidade": cidade or "Geral",
                    "Bairro": b_n,
                    "Setor": s_i,
                    "Nivel": ESCALA_SETOR_URBANO_CRITERIOS[s_i][0],
                    "Origem": "IA (Escala Oficial 1–5)",
                })
        return out
    except Exception:
        return []


def padronizar_setor_urbano_por_bairro(
    df_in,
    df_tabela_setor,
    cidade_padrao="",
    api_key="",
    usar_ia_novos=True,
    sobrescrever_existentes=True,
):
    """
    Aplica a regra de 1 Setor Urbano por Bairro em TODA a planilha (inclusive nos dados que já existem!):
      1) Se o bairro já está na tabela oficial/salva -> aplica o setor oficial em todas as linhas do bairro;
      2) Se o bairro ainda NÃO está na tabela -> pede para a IA classificar 1 setor único (1 a 5) na escala oficial
         (ou usa a moda/mediana do bairro se offline), salva na tabela e aplica em todas as linhas do bairro.
    Retorna: (df_ajustado, df_tabela_atualizada, resumo_dict)
    """
    if df_in is None or len(df_in) == 0:
        return df_in, df_tabela_setor, {"ajustados": 0, "bairros_tabela": 0, "bairros_ia": 0, "bairros_resumo": []}

    df = df_in.copy()
    if "Setor Urbano" not in df.columns:
        df["Setor Urbano"] = np.nan
    if "Bairro" not in df.columns:
        return df, df_tabela_setor, {"ajustados": 0, "bairros_tabela": 0, "bairros_ia": 0, "bairros_resumo": []}

    tab = df_tabela_setor.copy() if (df_tabela_setor is not None and len(df_tabela_setor) > 0) else obter_tabela_setor_padrao_df()

    grupos = {}
    for idx, row in df.iterrows():
        b_raw = str(row.get("Bairro") or "").strip()
        if not b_raw or b_raw.lower() in ("nan", "none"):
            continue
        c_raw = str(row.get("Cidade") or cidade_padrao or "").strip()
        if c_raw.lower() in ("nan", "none"):
            c_raw = cidade_padrao or "Geral"
        key = (_norm_cidade_setor(c_raw), _norm_bairro_setor(b_raw))
        if not key[1]:
            continue
        if key not in grupos:
            grupos[key] = {"cidade": c_raw, "bairro": b_raw, "idxs": []}
        grupos[key]["idxs"].append(idx)

    resolvidos = {}
    desconhecidos_por_cid = {}

    for key, info in grupos.items():
        s_hit, b_ref = buscar_setor_bairro_na_tabela(tab, info["cidade"], info["bairro"])
        if s_hit is not None:
            resolvidos[key] = (s_hit, f"Tabela Oficial ({b_ref})")
        else:
            desconhecidos_por_cid.setdefault(info["cidade"], []).append((key[0], key[1], info["bairro"]))

    novos_tab_rows = []
    bairros_ia_cnt = 0
    for cid_lbl, lista_desc in desconhecidos_por_cid.items():
        nomes_b = [x[2] for x in lista_desc]
        classifs_ia = []
        if usar_ia_novos and api_key:
            classifs_ia = classificar_bairros_desconhecidos_ia(api_key, cid_lbl, nomes_b, tab)
            if classifs_ia:
                novos_tab_rows.extend(classifs_ia)

        mapa_ia = {_norm_bairro_setor(it["Bairro"]): int(it["Setor"]) for it in classifs_ia}
        for cn, bn, b_lbl in lista_desc:
            if bn in mapa_ia:
                resolvidos[(cn, bn)] = (mapa_ia[bn], "IA (Escala 1–5)")
                bairros_ia_cnt += 1
            else:
                idxs_g = grupos[(cn, bn)]["idxs"]
                vals_ex = pd.to_numeric(_normalizar_num_ptbr(df.loc[idxs_g, "Setor Urbano"]), errors="coerce").dropna()
                if len(vals_ex) > 0:
                    modas = vals_ex.round().clip(1, 5).mode()
                    s_fb = int(modas.iloc[0]) if len(modas) > 0 else int(round(float(vals_ex.median())))
                else:
                    s_fb = 3
                resolvidos[(cn, bn)] = (s_fb, "Moda da Base (revisar)")
                novos_tab_rows.append({
                    "Cidade": cid_lbl or "Geral",
                    "Bairro": b_lbl,
                    "Setor": s_fb,
                    "Nivel": ESCALA_SETOR_URBANO_CRITERIOS[s_fb][0],
                    "Origem": "Moda da Base",
                })

    if novos_tab_rows:
        tab = _mesclar_tabelas_setor(tab, pd.DataFrame(novos_tab_rows))

    n_ajustados = 0
    resumo_bairros = []
    for key, info in grupos.items():
        if key not in resolvidos:
            continue
        s_final, ori_lbl = resolvidos[key]
        vals_antes = pd.to_numeric(_normalizar_num_ptbr(df.loc[info["idxs"], "Setor Urbano"]), errors="coerce")
        unicos_antes = sorted({int(round(v)) for v in vals_antes.dropna().tolist()})
        alterou_neste = 0
        for idx_r in info["idxs"]:
            v_old = pd.to_numeric(_normalizar_num_ptbr(pd.Series([df.at[idx_r, "Setor Urbano"]])), errors="coerce").iloc[0]
            if sobrescrever_existentes or pd.isna(v_old):
                if pd.isna(v_old) or abs(float(v_old) - float(s_final)) > 1e-6:
                    df.at[idx_r, "Setor Urbano"] = float(s_final)
                    n_ajustados += 1
                    alterou_neste += 1
                    if "Rastreio_Detetive" in df.columns:
                        nota_s = f"Setor Urbano ajustado p/ {s_final} ({ori_lbl})"
                        df.at[idx_r, "Rastreio_Detetive"] = _append_rastreio(df.at[idx_r, "Rastreio_Detetive"], nota_s)

        resumo_bairros.append({
            "Cidade": info["cidade"],
            "Bairro": info["bairro"],
            "Amostras": len(info["idxs"]),
            "Antes": ", ".join(str(x) for x in unicos_antes) if unicos_antes else "Vazio",
            "Setor Aplicado": s_final,
            "Nível": ESCALA_SETOR_URBANO_CRITERIOS[s_final][0],
            "Alteradas": alterou_neste,
            "Origem": ori_lbl,
        })

    resumo = {
        "ajustados": n_ajustados,
        "bairros_tabela": sum(1 for v in resolvidos.values() if "Tabela" in v[1]),
        "bairros_ia": bairros_ia_cnt,
        "bairros_resumo": sorted(resumo_bairros, key=lambda x: (x["Cidade"], -x["Setor Aplicado"], x["Bairro"])),
    }
    return df, tab, resumo


def detectar_inconsistencias_setor_bairro(df_in):
    """Retorna lista de bairros que possuem mais de um valor de Setor Urbano na mesma planilha (ex.: 3 a 5)."""
    if df_in is None or len(df_in) == 0 or "Bairro" not in df_in.columns or "Setor Urbano" not in df_in.columns:
        return []
    df = df_in.copy()
    df["_bn"] = df["Bairro"].apply(_norm_bairro_setor)
    df["_sn"] = _normalizar_num_ptbr(df["Setor Urbano"])
    incons = []
    for bn, grp in df[df["_bn"].ne("") & df["_sn"].notna()].groupby("_bn"):
        vals = sorted({round(float(v), 2) for v in grp["_sn"].tolist()})
        if len(vals) > 1:
            nome_exib = str(grp["Bairro"].iloc[0])
            incons.append(f"**{nome_exib}** (setores: {', '.join(str(int(x) if x.is_integer() else x) for x in vals)})")
    return incons


def _calcular_bbox_kml(setores):
    """Calcula a caixa envolvente (min_lat, max_lat, min_lon, max_lon) dos polígonos do KML para evitar falsos positivos em outras cidades."""
    if not setores:
        return None
    lats, lons = [], []
    for s in setores:
        polys = s.get("poligonos") or s.get("polygons") or ([s["poligono"]] if s.get("poligono") else [])
        for poly in polys:
            for pt in poly:
                if len(pt) >= 2:
                    a, b = float(pt[0]), float(pt[1])
                    if -75.0 <= a <= -30.0 and -35.0 <= b <= 7.0:
                        lons.append(a)
                        lats.append(b)
                    elif -35.0 <= a <= 7.0 and -75.0 <= b <= -30.0:
                        lats.append(a)
                        lons.append(b)
    if not lats or not lons:
        return None
    return (min(lats), max(lats), min(lons), max(lons))


def _ponto_no_bbox(lat, lon, bbox, margem=0.18):
    """Valida se (lat, lon) está no Brasil e dentro da região do KML (com margem de ~18 km)."""
    if not (-34.5 <= lat <= 6.0 and -74.5 <= lon <= -34.0):
        return False
    if bbox is None:
        return True
    min_la, max_la, min_lo, max_lo = bbox
    return (min_la - margem <= lat <= max_la + margem) and (min_lo - margem <= lon <= max_lo + margem)


def _limpar_endereco_para_geo(endereco):
    """Limpa abreviações e ruídos comuns de planilhas/SisReN para melhorar a taxa de acerto no OSM."""
    e = str(endereco or "").strip()
    if not e or e.lower() in ("nan", "none"):
        return "", ""
    if "em apura" in e.lower():
        return "", ""
    e = re.sub(r"\s+", " ", e).strip()
    e = re.sub(r"^(r\.|r\s+)\s*", "Rua ", e, flags=re.IGNORECASE)
    e = re.sub(r"^(av\.|av\s+)\s*", "Avenida ", e, flags=re.IGNORECASE)
    e = re.sub(r"\bn[º°o\.]*\s*(\d+)", r"\1", e, flags=re.IGNORECASE)
    e = re.sub(r"\s+", " ", e).strip()
    sem_num = re.sub(r",?\s*\b\d+[A-Za-z]?\b.*$", "", e).strip(" ,.-")
    return e, sem_num


def _consultar_photon_osm(query, bbox=None, timeout=8):
    """Consulta o geocodificador gratuito Photon (Komoot/OSM), tolerante a falta de acentos."""
    params = {"q": query, "limit": 5}
    if bbox is not None:
        min_la, max_la, min_lo, max_lo = bbox
        params["lat"] = round((min_la + max_la) / 2.0, 5)
        params["lon"] = round((min_lo + max_lo) / 2.0, 5)
    url = "https://photon.komoot.io/api/?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"User-Agent": "AvaliaPro-NBR14653/2.0"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        for feat in (data.get("features") or []):
            coords = (feat.get("geometry") or {}).get("coordinates") or []
            if len(coords) >= 2:
                lon, lat = float(coords[0]), float(coords[1])
                if _ponto_no_bbox(lat, lon, bbox):
                    return round(lat, 6), round(lon, 6)
    except Exception:
        pass
    return None, None


def _consultar_nominatim_osm(query, bbox=None, timeout=8):
    """Consulta o geocodificador gratuito Nominatim (OpenStreetMap) com viewbox opcional do KML."""
    params = {
        "q": query,
        "format": "json",
        "limit": 3,
        "countrycodes": "br",
    }
    if bbox is not None:
        min_la, max_la, min_lo, max_lo = bbox
        params["viewbox"] = f"{min_lo - 0.15:.5f},{max_la + 0.15:.5f},{max_lo + 0.15:.5f},{min_la - 0.15:.5f}"
    url = "https://nominatim.openstreetmap.org/search?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"User-Agent": "AvaliaPro-NBR14653/2.0 (avaliacao-imoveis)"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            items = json.loads(resp.read().decode("utf-8"))
        for it in (items or []):
            lat, lon = float(it["lat"]), float(it["lon"])
            if _ponto_no_bbox(lat, lon, bbox):
                return round(lat, 6), round(lon, 6)
    except Exception:
        pass
    return None, None


def geocodificar_endereco_gratuito(endereco, bairro="", cidade="", uf="", bbox_kml=None, cache_geo=None):
    """
    Geocodifica um endereço brasileiro gratuitamente (sem chave paga do Google Maps) em 3 níveis:
      1) Endereço completo (rua + número + bairro + cidade) via Photon e Nominatim;
      2) Logradouro sem número (rua + bairro + cidade) via Photon e Nominatim;
      3) Centróide do Bairro (bairro + cidade) como fallback seguro.
    Retorna: (lat, lon, precisao_str) onde precisao_str in ('Exata/Rua', 'Rua', 'Bairro', '').
    """
    cache = cache_geo if isinstance(cache_geo, dict) else {}
    end_limpo, rua_sem_num = _limpar_endereco_para_geo(endereco)
    bai = str(bairro or "").strip()
    if bai.lower() in ("nan", "none"):
        bai = ""
    cid = str(cidade or "").strip()
    if cid.lower() in ("nan", "none"):
        cid = ""
    uf_s = str(uf or "").strip()
    if uf_s.lower() in ("nan", "none"):
        uf_s = ""

    sufixo_local = ", ".join([x for x in [bai, cid, uf_s, "Brasil"] if x])
    if not end_limpo and not bai:
        return None, None, ""

    k_full = _norm_cmp_texto(f"{end_limpo}|{bai}|{cid}")
    if k_full and k_full in cache:
        return cache[k_full]

    if end_limpo:
        q1 = f"{end_limpo}, {sufixo_local}" if sufixo_local else f"{end_limpo}, Brasil"
        lat, lon = _consultar_photon_osm(q1, bbox=bbox_kml)
        if lat is None:
            lat, lon = _consultar_nominatim_osm(q1, bbox=bbox_kml)
            time.sleep(0.35)
        if lat is not None:
            res = (lat, lon, "Exata/Rua")
            if k_full:
                cache[k_full] = res
            return res

    if rua_sem_num and rua_sem_num.lower() != end_limpo.lower():
        k_rua = _norm_cmp_texto(f"RUA|{rua_sem_num}|{bai}|{cid}")
        if k_rua in cache:
            res_r = cache[k_rua]
            if k_full:
                cache[k_full] = res_r
            return res_r
        q2 = f"{rua_sem_num}, {sufixo_local}" if sufixo_local else f"{rua_sem_num}, Brasil"
        lat, lon = _consultar_photon_osm(q2, bbox=bbox_kml)
        if lat is None:
            lat, lon = _consultar_nominatim_osm(q2, bbox=bbox_kml)
            time.sleep(0.35)
        if lat is not None:
            res = (lat, lon, "Rua")
            cache[k_rua] = res
            if k_full:
                cache[k_full] = res
            return res

    if bai and cid:
        k_bai = _norm_cmp_texto(f"BAIRRO|{bai}|{cid}")
        if k_bai in cache:
            res_b = cache[k_bai]
            if k_full:
                cache[k_full] = res_b
            return res_b
        q3 = f"{bai}, {cid}, {uf_s}, Brasil" if uf_s else f"{bai}, {cid}, Brasil"
        lat, lon = _consultar_photon_osm(q3, bbox=bbox_kml)
        if lat is None:
            lat, lon = _consultar_nominatim_osm(q3, bbox=bbox_kml)
            time.sleep(0.35)
        if lat is not None:
            res = (lat, lon, "Bairro")
            cache[k_bai] = res
            if k_full:
                cache[k_full] = res
            return res

    return None, None, ""


def estimar_terreno_padrao_regional(df_in, cidade_padrao="", tipologia_padrao=""):
    """
    Aprende o padrão regional de Área de Terreno com a própria base ativa:
    para casas/imóveis sem terreno preenchido, busca imóveis da mesma tipologia e bairro (ou cidade)
    com área construída semelhante (±25%) e aplica a mediana regional, registrando em Rastreio_Detetive.
    Nunca sobrescreve terrenos já preenchidos.
    """
    df = padronizar_para_planilha_mae(df_in, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    if len(df) == 0:
        return df, 0

    ar_const = pd.to_numeric(df["Área Total (m²)"], errors="coerce").fillna(
        pd.to_numeric(df["Área Privativa (m²)"], errors="coerce")
    )
    ar_terr = pd.to_numeric(df["Área Terreno (m²)"], errors="coerce")

    n_est = 0
    for idx, row in df.iterrows():
        tip_row = _canon_tipologia(row.get("Tipologia") or tipologia_padrao)
        if tip_row == "Apto":
            continue
        t_val = ar_terr.loc[idx]
        c_val = ar_const.loc[idx]
        if (pd.notna(t_val) and t_val > 0) or pd.isna(c_val) or c_val <= 0:
            continue

        bai_norm = _norm_cmp_texto(row.get("Bairro"))
        cid_norm = _norm_cmp_texto(row.get("Cidade") or cidade_padrao)

        mask_valido = (ar_terr.notna()) & (ar_terr > 0) & (df.index != idx)
        mask_tip = df["Tipologia"].apply(lambda x: _canon_tipologia(x or tipologia_padrao) == tip_row)
        mask_faixa = ar_const.notna() & (ar_const >= c_val * 0.75) & (ar_const <= c_val * 1.25)

        est_val = None
        nota_origem = ""

        # Nível 1: Mesmo bairro + faixa de área construída semelhante (±25%)
        if bai_norm:
            mask_bai = df["Bairro"].apply(_norm_cmp_texto) == bai_norm
            cand1 = df[mask_valido & mask_tip & mask_bai & mask_faixa]
            if len(cand1) >= 2:
                est_val = round(float(ar_terr.loc[cand1.index].median()), 1)
                nota_origem = f"Terreno estimado ({est_val:.0f} m²) pelo padrão da base ({tip_row}s ~{c_val:.0f} m² em {row.get('Bairro')})"

        # Nível 2: Mesma cidade + faixa de área construída semelhante (±25%)
        if est_val is None and cid_norm:
            mask_cid = df["Cidade"].apply(_norm_cmp_texto) == cid_norm
            cand2 = df[mask_valido & mask_tip & mask_cid & mask_faixa]
            if len(cand2) >= 2:
                est_val = round(float(ar_terr.loc[cand2.index].median()), 1)
                nota_origem = f"Terreno estimado ({est_val:.0f} m²) pelo padrão da base ({tip_row}s ~{c_val:.0f} m² em {row.get('Cidade') or cidade_padrao})"

        # Nível 3: Mediana da relação Terreno/Construção da base na mesma tipologia
        if est_val is None:
            cand3 = df[mask_valido & mask_tip & ar_const.notna() & (ar_const > 0)]
            if len(cand3) >= 2:
                ratios = (ar_terr.loc[cand3.index] / ar_const.loc[cand3.index]).dropna()
                if len(ratios) >= 2:
                    med_r = float(ratios.median())
                    est_val = round(float(c_val * med_r), 1)
                    nota_origem = f"Terreno estimado ({est_val:.0f} m²) via relação média Terreno/Constr. ({med_r:.2f}x) da base"

        if est_val is not None and est_val > 0:
            df.at[idx, "Área Terreno (m²)"] = est_val
            df.at[idx, "Rastreio_Detetive"] = _append_rastreio(df.at[idx, "Rastreio_Detetive"], nota_origem)
            n_est += 1

    if n_est > 0:
        df = padronizar_para_planilha_mae(df, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    return df, n_est


def modo_detetive_anuncio(api_key, texto_anuncio, fotos_bytes=None, cidade="", bairro="", tipologia="Casa"):
    """
    Analisa anúncio sem descartar por falta de rua: faz trabalho de detetive cruzando
    fotos, descrição, pontos de referência e busca na internet (anúncios duplicados, Google Maps / Street View)
    para inferir rua/número, coordenadas, área de terreno pelo padrão do bairro e demais variáveis.
    """
    from google.genai import types

    prompt_det = f"""
Você é um Engenheiro de Avaliações investigativo (ABNT NBR 14.653-2, SisReN / SisDEA).
Analise o anúncio abaixo (e as fotos, se enviadas) e use a busca na internet (Google Search) para fazer um TRABALHO DE DETETIVE:
1. Se o anúncio NÃO trouxer nome da rua ou número, cruze descrição, nome do condomínio/loteamento, pontos de referência, imobiliária/código do anúncio e características visuais das fotos na internet e no Google Maps / Street View para tentar localizar a rua mais provável (ou o trecho/referência principal do bairro). NUNCA descarte o imóvel por falta de endereço completo.
2. Se for casa/lote/comercial e o anúncio NÃO informar Área de Terreno, pesquise o padrão de lote/meio-lote daquele bairro ou loteamento e estime de forma coerente com a área construída.
3. Estime pelas fotos e texto as escalas CAIXA:
   - Padrão de Acabamento: 1 a 7 (1=Mínimo, 2=Baixo, 3=Normal/Baixo, 4=Normal, 5=Normal/Alto, 6=Alto, 7=Luxo)
   - Estado de Conservação: 1 a 6 (1=Demolição, 2=Ruim, 3=Reparos Imp., 4=Reparos Simples, 5=Bom, 6=Novo/Reformado)
   - Setor Urbano: 1 a 5 (3=Médio Consolidado)
   - Varanda: 0=Sem, 1=Comum, 2=Gourmet | Infra Lazer: 1=Sem, 2=Básica, 3=Básica+Piscina
   - Oferta/Transação: 0 (Oferta)

CONTEXTO DO CÁLCULO: Cidade={cidade or 'Não informada'} | Bairro={bairro or 'Não informado'} | Tipologia={tipologia}

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "Endereço": "",
  "Complemento": "",
  "Bairro": "{bairro}",
  "Cidade": "{cidade}",
  "CEP": "",
  "Informante": "",
  "Telefone": "",
  "Link_Anuncio": "",
  "Tipologia": "{tipologia}",
  "Latitude": null,
  "Longitude": null,
  "Setor Urbano": 3,
  "Área Privativa (m²)": null,
  "Área Total (m²)": null,
  "Área Terreno (m²)": null,
  "Padrão de Acabamento": 4,
  "Estado de Conservação": 5,
  "Idade Aparente": null,
  "Nº de Pavimentos": null,
  "Andar": null,
  "Elevador": null,
  "Dormitórios": null,
  "Suítes": null,
  "Banheiros": null,
  "Total Geral de Vagas": null,
  "Varanda": null,
  "Infra Lazer": null,
  "Condomínio (R$/mês)": null,
  "IPTU Anual (R$)": null,
  "Oferta/Transação": 0,
  "Valor Total (R$)": null,
  "Valor Unitário (R$/m²)": null,
  "Rastreio_Detetive": "Explique brevemente o que veio do anúncio e o que foi inferido via Web/Maps/Fotos"
}}
```
"""
    conteudos = [prompt_det, f"=== ANÚNCIO ===\n{texto_anuncio.strip()}"]
    for fb, fmime in (fotos_bytes or []):
        conteudos.append(types.Part.from_bytes(data=fb, mime_type=fmime or "image/jpeg"))

    resp, _mod_da, _uw_da, _av_da = _chamar_gemini_inteligente(
        api_key=api_key,
        contents=conteudos,
        tipo_tarefa="profundo",
        usar_web=True,
        temperature=0.15,
    )

    dados = _extrair_json_bloco(getattr(resp, "text", "") or "")
    if not dados:
        # Fallback para o extrator padrão
        dados = extrair_imovel_de_pdf_e_fotos(api_key=api_key, texto_extra=texto_anuncio, fotos_bytes=fotos_bytes or []) or {}
    if not str(dados.get("Endereço") or dados.get("endereco") or "").strip():
        bai_fb = str(dados.get("Bairro") or bairro or "Região").strip()
        dados["Endereço"] = f"Imóvel em {bai_fb} (endereço em apuração)"
        dados["Rastreio_Detetive"] = _append_rastreio(
            dados.get("Rastreio_Detetive"), "Endereço não localizado no anúncio/Maps; mantido para conferência"
        )
    return dados


def enriquecer_planilha_mae_web(
    api_key,
    df_base,
    cidade_padrao="",
    tipologia_padrao="",
    colunas_alvo=None,
    max_linhas=15,
    callback_progresso=None,
    callback_status=None,
):
    """
    MODO DETETIVE COMPLETO:
    1) Aprende com a própria base para estimar Área de Terreno pelo padrão regional (mesmo bairro/cidade e faixa de área).
    2) Cruza na internet (anúncios, portais, imobiliárias, Google Maps e Street View) para localizar os imóveis,
       descobrir rua/número quando ausentes e completar variáveis faltantes da Planilha-Mãe (SisReN/SisDEA)
       sem nunca sobrescrever dados já informados pelo avaliador.
    """
    from google import genai
    from google.genai import types

    if callback_status:
        callback_status("📐 Analisando padrão regional da própria base para estimar terrenos faltantes...")

    df, n_terrenos_base = estimar_terreno_padrao_regional(
        df_base, cidade_padrao=cidade_padrao, tipologia_padrao=tipologia_padrao
    )

    if not api_key:
        stats = {
            "amostras_analisadas": len(df),
            "celulas_web": 0,
            "terrenos_base": n_terrenos_base,
            "enderecos_descobertos": 0,
            "usou_web_ok": False,
            "pendentes_restantes": 0,
            "msg": f"Estimativa regional concluída: **{n_terrenos_base} terreno(s)** estimado(s) pela própria base (informe a Chave Gemini para cruzar na web/Maps).",
        }
        return df, stats


    if not colunas_alvo:
        colunas_alvo = [
            "Endereço", "CEP", "Latitude", "Longitude", "Setor Urbano", "Renda Censitária (IBGE)",
            "Infraestrutura Urbana", "Localização / Vocação", "Área Privativa (m²)",
            "Área Total (m²)", "Área Terreno (m²)", "Testada / Frente (m)", "Topografia",
            "Situação na Quadra", "Padrão de Acabamento", "Estado de Conservação",
            "Idade Aparente", "Nº de Pavimentos", "Andar", "Elevador", "Dormitórios",
            "Suítes", "Banheiros", "Total Geral de Vagas", "Varanda", "Infra Lazer",
            "Piscina / Área Gourmet", "Condomínio (R$/mês)", "IPTU Anual (R$)", "Oferta/Transação",
        ]

    # Identifica linhas com lacunas nas colunas alvo
    indices_todos = []
    for idx, row in df.iterrows():
        tem_ref = any(
            str(row.get(c, "")).strip() not in ("", "nan", "None")
            for c in ("Endereço", "Link_Anuncio", "Bairro", "Informante")
        )
        if not tem_ref:
            continue
        faltam = []
        tip_r = _canon_tipologia(row.get("Tipologia") or tipologia_padrao)
        for ca in colunas_alvo:
            if ca == "Área Terreno (m²)" and tip_r == "Apto":
                continue
            if ca in df.columns:
                val = row[ca]
                s_v = str(val).strip()
                vazio = (pd.isna(val)) or (s_v in ("", "nan", "None")) or (
                    ca == "Endereço" and ("em apuração" in s_v.lower() or len(s_v) < 5)
                )
                if vazio:
                    faltam.append(ca)
        if faltam:
            indices_todos.append((idx, faltam))

    total_com_lacuna = len(indices_todos)
    indices_para_buscar = indices_todos[:max_linhas]
    pendentes_restantes = max(0, total_com_lacuna - len(indices_para_buscar))

    if not indices_para_buscar:
        stats = {
            "amostras_analisadas": 0,
            "celulas_web": 0,
            "terrenos_base": n_terrenos_base,
            "enderecos_descobertos": 0,
            "usou_web_ok": True,
            "pendentes_restantes": 0,
            "msg": f"Modo Detetive concluído: **{n_terrenos_base} terreno(s)** estimado(s) pelo padrão da base; nenhuma lacuna web pendente.",
        }
        return df, stats

    lote_tam = 5
    celulas_web = 0
    enderecos_descobertos = 0
    usou_web_ok = True
    total_lotes = (len(indices_para_buscar) + lote_tam - 1) // lote_tam

    for b_idx in range(total_lotes):
        lote = indices_para_buscar[b_idx * lote_tam : (b_idx + 1) * lote_tam]
        if callback_status:
            callback_status(
                f"🕵️ Modo Detetive — Lote {b_idx + 1}/{total_lotes}: cruzando {len(lote)} imóvel(is) em anúncios, Google Maps e Street View..."
            )
        itens_prompt = []
        for idx, faltam in lote:
            row = df.loc[idx]
            itens_prompt.append({
                "linha_id": int(idx),
                "endereco": str(row.get("Endereço", "")),
                "complemento": str(row.get("Complemento", "")),
                "bairro": str(row.get("Bairro", "")),
                "cidade": str(row.get("Cidade", "") or cidade_padrao),
                "tipologia": str(row.get("Tipologia", "") or tipologia_padrao),
                "informante": str(row.get("Informante", "")),
                "telefone": str(row.get("Telefone", "")),
                "link": str(row.get("Link_Anuncio", "")),
                "area_total": None if pd.isna(row.get("Área Total (m²)")) else float(row.get("Área Total (m²)")),
                "area_privativa": None if pd.isna(row.get("Área Privativa (m²)")) else float(row.get("Área Privativa (m²)")),
                "valor_total": None if pd.isna(row.get("Valor Total (R$)")) else float(row.get("Valor Total (R$)")),
                "valor_unitario": None if pd.isna(row.get("Valor Unitário (R$/m²)")) else float(row.get("Valor Unitário (R$/m²)")),
                "campos_faltantes": faltam,
            })

        prompt_enriq = f"""
Você é um Engenheiro de Avaliações operando em MODO DETETIVE (ABNT NBR 14.653-2, SisReN e SisDEA Web).
Use a busca na internet (Google Search) para localizar cada imóvel abaixo cruzando endereço, bairro, imobiliária/informante, preço, área e referências em portais (ZAP, VivaReal, OLX, Imovelweb, imobiliárias locais) e referências do Google Maps / Street View / Correios / IBGE.

OBJETIVOS DO MODO DETETIVE:
1. Localizar o imóvel em anúncios ou no Google Maps / Street View para completar o máximo possível dos `campos_faltantes` (ex.: rua/número quando ausente, CEP, coordenadas Lat/Lon, dormitórios, suítes, banheiros, vagas, pavimentos, elevador, lazer, varanda, padrão, conservação, condomínio, IPTU, setor urbano, renda IBGE).
2. Se `Área Terreno (m²)` estiver faltando em casa/lote/comercial e não constar no anúncio, pesquise o padrão de lote/meio-lote daquele bairro/loteamento e estime um valor coerente com a área construída, explicando no campo `rastreio`.
3. Se NÃO houver evidência razoável para um campo, devolva `null` (NUNCA chute valores sem base).
4. Respeite rigorosamente as escalas numéricas oficiais:
   - `Padrão de Acabamento`: 1 a 7 (1=Mínimo, 2=Baixo, 3=Normal/Baixo, 4=Normal, 5=Normal/Alto, 6=Alto, 7=Luxo)
   - `Estado de Conservação`: 1 a 6 (1=Demolição, 2=Ruim, 3=Reparos Imp., 4=Reparos Simples, 5=Bom, 6=Novo/Reformado)
   - `Setor Urbano`, `Localização / Vocação`, `Infraestrutura Urbana`: 1 a 5 (1=Baixo, 3=Médio Consolidado, 5=Alto Padrão)
   - `Topografia`: 1=Aclive/Declive acentuado, 2=Leve, 3=Plano | `Situação na Quadra`: 1=Meio de quadra, 2=Esquina
   - `Elevador`, `Piscina / Área Gourmet`, `Oferta/Transação`: 0 ou 1 (Oferta=0, Transação=1)
   - `Varanda`: 0=Sem, 1=Comum, 2=Gourmet | `Infra Lazer`: 1=Sem, 2=Básica, 3=Básica+Piscina

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "resultados": [
    {{
      "linha_id": 0,
      "rastreio": "Cruzamento Web/Maps: completou CEP, Lat/Lon, Dormitórios e Terreno (padrão meio-lote 125m² do bairro)",
      "campos": {{
        "CEP": "35160-000",
        "Latitude": -19.4701,
        "Longitude": -42.5367,
        "Setor Urbano": 3
      }}
    }}
  ]
}}
```

IMÓVEIS PARA INVESTIGAR NO MODO DETETIVE:
{json.dumps(itens_prompt, ensure_ascii=False, indent=2)}
"""
        resp, _mod_enr, uw_lote, _av_lote = _chamar_gemini_inteligente(
            api_key=api_key,
            contents=prompt_enriq,
            tipo_tarefa="rapido",
            usar_web=True,
            temperature=0.1,
        )
        if not uw_lote:
            usou_web_ok = False

        dados_lote = _extrair_json_bloco(getattr(resp, "text", "") or "")
        for item_res in (dados_lote.get("resultados") or []):
            lid = item_res.get("linha_id")
            campos_novos = item_res.get("campos") or {}
            rastreio_ia = str(item_res.get("rastreio") or "").strip()
            if lid is None or lid not in df.index:
                continue
            preencheu_nesta = []
            for col_c, val_c in campos_novos.items():
                if col_c not in df.columns or val_c is None:
                    continue
                val_atual = df.at[lid, col_c]
                s_at = str(val_atual).strip()
                esta_vazio = pd.isna(val_atual) or (s_at in ("", "nan", "None")) or (
                    col_c == "Endereço" and ("em apuração" in s_at.lower() or len(s_at) < 5)
                )
                if not esta_vazio:
                    continue  # Nunca sobrescreve dado informado pelo avaliador
                if col_c in COLUNAS_TEXTO_MAE:
                    txt_v = str(val_c).strip()
                    if txt_v and txt_v.lower() not in ("null", "none", "n/d"):
                        df.at[lid, col_c] = txt_v
                        celulas_web += 1
                        preencheu_nesta.append(col_c)
                        if col_c == "Endereço":
                            enderecos_descobertos += 1
                else:
                    try:
                        num_v = float(str(val_c).replace(",", "."))
                        df.at[lid, col_c] = num_v
                        celulas_web += 1
                        preencheu_nesta.append(col_c)
                    except Exception:
                        pass

            if preencheu_nesta:
                nota_row = rastreio_ia if rastreio_ia else ("Detetive Web/Maps: " + ", ".join(preencheu_nesta[:6]))
                df.at[lid, "Rastreio_Detetive"] = _append_rastreio(df.at[lid, "Rastreio_Detetive"], nota_row)

        if callback_progresso:
            callback_progresso((b_idx + 1) / total_lotes)
        if b_idx < total_lotes - 1:
            time.sleep(1.2)

    # Recalcula campos deriváveis após preenchimento web
    df = padronizar_para_planilha_mae(df, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    msg_pend = f" (Restam {pendentes_restantes} amostra(s) — clique no botão do Modo Detetive para continuar.)" if pendentes_restantes > 0 else ""
    status_msg = (
        f"Modo Detetive concluiu **{len(indices_para_buscar)} amostra(s)**: "
        f"**+{celulas_web} célula(s)** via Web/Maps/Street View · "
        f"**+{n_terrenos_base} terreno(s)** pelo padrão regional da base"
        + (f" · **+{enderecos_descobertos} endereço(s)** localizado(s)" if enderecos_descobertos > 0 else "")
        + "."
        + msg_pend
        + ("" if usou_web_ok else " (Aviso: Google Search indisponível na chave; usadas estimativas de referência.)")
    )
    stats = {
        "amostras_analisadas": len(indices_para_buscar),
        "celulas_web": celulas_web,
        "terrenos_base": n_terrenos_base,
        "enderecos_descobertos": enderecos_descobertos,
        "usou_web_ok": usou_web_ok,
        "pendentes_restantes": pendentes_restantes,
        "msg": status_msg,
    }
    return df, stats


def ler_planilha_mae(file_or_bytes, sheet_name=None):
    """
    Lê Excel detectando automaticamente a linha de cabeçalho, calculando Valor Unitário se necessário
    e reconhecendo itens e variáveis desabilitados com '*' (padrão SisReN).
    """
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
    raw_cols = [str(c).replace("\n", " ").strip() for c in df.columns]
    df.columns = raw_cols
    df = df.dropna(how="all").reset_index(drop=True)

    # 1) Detecta variáveis marcadas com '*' no cabeçalho (ex.: '* Dormitórios', '* Estado Conservação')
    rev_map_ast = {}
    for canon, syns in SINONIMOS_PLANILHA_MAE.items():
        rev_map_ast[_norm_colname(canon)] = canon
        for sy in syns:
            rev_map_ast[_norm_colname(sy)] = canon
    rev_sorted_ast = sorted(rev_map_ast.items(), key=lambda kv: len(kv[0]), reverse=True)
    vars_desab_ast = []
    for c_orig in raw_cols:
        if c_orig.lstrip().startswith("*"):
            cn = _norm_colname(c_orig)
            canon = rev_map_ast.get(cn)
            if canon is None:
                for k_syn, k_can in rev_sorted_ast:
                    if len(k_syn) >= 5 and k_syn != "estado" and k_syn in cn:
                        canon = k_can
                        break
            vars_desab_ast.append(canon or c_orig.lstrip("* ").strip())

    # 2) Detecta linhas desabilitadas com '*' na coluna Dado (ou Status_SisReN_SisDEA == DESABILITADO)
    if "Habilitado" not in df.columns:
        col_dado = next((c for c in df.columns if _norm_colname(c) in ("dado", "dad", "n dado", "no dado", "item", "id")), None)
        col_st = next((c for c in df.columns if "status" in _norm_colname(c)), None)
        if col_dado is not None and df[col_dado].astype(str).str.contains(r"\*", regex=True, na=False).any():
            df["Habilitado"] = ~df[col_dado].astype(str).str.contains(r"\*", regex=True, na=False)
        elif col_st is not None and df[col_st].astype(str).str.upper().str.contains("DESABILITAD", na=False).any():
            df["Habilitado"] = ~df[col_st].astype(str).str.upper().str.contains("DESABILITAD", na=False)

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
    df = padronizar_para_planilha_mae(df)
    df.attrs["vars_desabilitadas_ast"] = sorted(set(vars_desab_ast))
    return df, xls.sheet_names, aba


def _expandir_cabecalho_sisren_truncado(nome_col):
    """Expande cabeçalhos truncados com '...' do relatório PDF do SisReN Windows para o nome completo canônico."""
    s = str(nome_col or "").replace("\n", " ").strip()
    s_clean = re.sub(r"\.{2,}$", "", s.lstrip("* ").strip()).strip()
    n = _norm_colname(s_clean)

    mapa_prefixos = [
        ("valor unit", "Valor Unitário (R$/m²)"),
        ("valor tot", "Valor Total (R$)"),
        ("area de te", "Área Terreno (m²)"),
        ("area terr", "Área Terreno (m²)"),
        ("area priv", "Área Privativa (m²)"),
        ("area tot", "Área Total (m²)"),
        ("area const", "Área Total (m²)"),
        ("relacao te", "Relação Terreno/Construção"),
        ("padrao ac", "Padrão de Acabamento"),
        ("estado co", "Estado de Conservação"),
        ("conservac", "Estado de Conservação"),
        ("dormitor", "Dormitórios"),
        ("setor urb", "Setor Urbano"),
        ("renda cen", "Renda Censitária (IBGE)"),
        ("localizac", "Localização / Vocação"),
        ("infraestr", "Infraestrutura Urbana"),
        ("idade apa", "Idade Aparente"),
        ("condomin", "Condomínio (R$/mês)"),
        ("situacao ", "Situação na Quadra"),
        ("topografi", "Topografia"),
        ("complemen", "Complemento"),
        ("informant", "Informante"),
    ]
    for pref, canon in mapa_prefixos:
        if n.startswith(pref):
            return canon
    return s_clean or s


def _extrair_paginas_sisren_pdfplumber(pdf_bytes):
    """Tenta extrair as tabelas do PDF do SisReN usando pdfplumber (se instalado)."""
    import pdfplumber
    blocos_por_dado = {}
    ordem_dados = []
    cols_ordem = []
    vars_ast = set()

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables() or []
            tab_dados = None
            for t in tables:
                if t and len(t) >= 2 and any(_norm_colname(c) == "dado" for c in t[0]):
                    tab_dados = t
                    break
            if not tab_dados:
                continue
            hdr = [str(c or "").replace("\n", " ").strip() for c in tab_dados[0]]
            idx_dado = next((i for i, h in enumerate(hdr) if _norm_colname(h) == "dado"), None)
            if idx_dado is None:
                continue

            cols_pagina = []
            for h in hdr[idx_dado + 1 :]:
                if not h:
                    cols_pagina.append("")
                    continue
                eh_ast = h.lstrip().startswith("*")
                h_exp = _expandir_cabecalho_sisren_truncado(h)
                if eh_ast:
                    vars_ast.add(h_exp)
                if h_exp not in cols_ordem:
                    cols_ordem.append(h_exp)
                cols_pagina.append(h_exp)

            for row in tab_dados[1:]:
                if idx_dado >= len(row):
                    continue
                dado_txt = str(row[idx_dado] or "").strip()
                star_txt = " ".join(str(row[i] or "") for i in range(idx_dado))
                m_num = re.search(r"\d+", dado_txt)
                if not m_num:
                    continue
                dado_id = int(m_num.group(0))
                if dado_id not in blocos_por_dado:
                    blocos_por_dado[dado_id] = {"Dado": dado_id, "Habilitado": True}
                    ordem_dados.append(dado_id)
                if "*" in star_txt or "*" in dado_txt:
                    blocos_por_dado[dado_id]["Habilitado"] = False
                for offset_c, h_exp in enumerate(cols_pagina):
                    ci = idx_dado + 1 + offset_c
                    if not h_exp or ci >= len(row):
                        continue
                    val = re.sub(r"\s+", " ", str(row[ci] or "").replace("\n", " ").strip())
                    if val:
                        blocos_por_dado[dado_id][h_exp] = val

    return blocos_por_dado, ordem_dados, cols_ordem, sorted(vars_ast)


def _extrair_paginas_sisren_pypdf(pdf_bytes):
    """Extrai tabelas do PDF do SisReN usando apenas pypdf (extraction_mode='layout') — zero dependências extras."""
    from pypdf import PdfReader
    reader = PdfReader(io.BytesIO(pdf_bytes))
    blocos_por_dado = {}
    ordem_dados = []
    cols_ordem = []
    vars_ast = set()

    for page in reader.pages:
        try:
            txt = page.extract_text(extraction_mode="layout") or ""
        except TypeError:
            txt = page.extract_text() or ""
        lines = txt.splitlines()
        hdr_idx = None
        for i, ln in enumerate(lines):
            if re.search(r"\bDado\b", ln) and len(re.split(r"\s{2,}", ln.strip())) >= 2:
                hdr_idx = i
                break
        if hdr_idx is None:
            continue

        hdr_line = lines[hdr_idx]
        tokens = [(m.start(), m.end(), m.group(0).strip()) for m in re.finditer(r"\S+(?: \S+)*", hdr_line)]
        idx_dado_tok = next((i for i, (_, _, t) in enumerate(tokens) if _norm_colname(t) == "dado"), None)
        if idx_dado_tok is None:
            continue

        col_specs = []
        for ti in range(idx_dado_tok + 1, len(tokens)):
            h_raw = tokens[ti][2]
            eh_ast = h_raw.lstrip().startswith("*")
            h_exp = _expandir_cabecalho_sisren_truncado(h_raw)
            if eh_ast:
                vars_ast.add(h_exp)
            if h_exp not in cols_ordem:
                cols_ordem.append(h_exp)
            col_specs.append((tokens[ti][0], tokens[ti][1], h_exp))

        dado_end = tokens[idx_dado_tok][1]

        for ln in lines[hdr_idx + 1 :]:
            if not ln.strip() or re.search(r"Página\s+\d+\s+de\s+\d+", ln, re.IGNORECASE):
                continue
            prefix = ln[: dado_end + 3]
            m_d = re.match(r"^\s*(\*?)\s*(\d+)\b", prefix)
            if not m_d:
                continue
            is_star = m_d.group(1) == "*"
            dado_id = int(m_d.group(2))
            if dado_id not in blocos_por_dado:
                blocos_por_dado[dado_id] = {"Dado": dado_id, "Habilitado": True}
                ordem_dados.append(dado_id)
            if is_star:
                blocos_por_dado[dado_id]["Habilitado"] = False

            rest_start = m_d.end()
            row_toks = [
                (m.start() + rest_start, m.end() + rest_start, m.group(0).strip())
                for m in re.finditer(r"\S+(?: \S+)*", ln[rest_start:])
            ]
            if len(row_toks) == len(col_specs):
                for (_, _, h_exp), (_, _, val) in zip(col_specs, row_toks):
                    blocos_por_dado[dado_id][h_exp] = val
            else:
                for rs, re_pos, val in row_toks:
                    def _dist(spec):
                        hs, he, _ = spec
                        ov = min(re_pos, he) - max(rs, hs)
                        if ov > 0:
                            return -ov
                        return min(abs(rs - hs), abs(re_pos - he))

                    best_spec = min(col_specs, key=_dist)
                    h_exp = best_spec[2]
                    if h_exp in blocos_por_dado[dado_id] and blocos_por_dado[dado_id][h_exp]:
                        blocos_por_dado[dado_id][h_exp] += " " + val
                    else:
                        blocos_por_dado[dado_id][h_exp] = val

    return blocos_por_dado, ordem_dados, cols_ordem, sorted(vars_ast)


def ler_pdf_tabela_sisren(pdf_bytes_or_file, cidade_default="", tipologia_default=""):
    """
    Lê relatórios de dados exportados em PDF pelo SisReN Windows (mesmo com colunas divididas
    horizontalmente em várias páginas), reconstrói a tabela única pela coluna `Dado`,
    preserva itens desabilitados com `*` na coluna `Habilitado` e identifica variáveis com `*`.
    Retorna: (df_mae_padronizado, df_sisren_limpo, info_dict)
    """
    if isinstance(pdf_bytes_or_file, (bytes, bytearray)):
        pdf_bytes = bytes(pdf_bytes_or_file)
    else:
        pdf_bytes = pdf_bytes_or_file.read()

    blocos, ordem, cols_ordem, vars_ast = {}, [], [], []
    metodo = "pypdf"
    try:
        blocos, ordem, cols_ordem, vars_ast = _extrair_paginas_sisren_pdfplumber(pdf_bytes)
        metodo = "pdfplumber"
    except Exception:
        blocos, ordem, cols_ordem, vars_ast = {}, [], [], []

    if not ordem:
        blocos, ordem, cols_ordem, vars_ast = _extrair_paginas_sisren_pypdf(pdf_bytes)
        metodo = "pypdf"

    if not ordem:
        return (
            pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO),
            pd.DataFrame(),
            {"sucesso": False, "erro": "Não encontrei tabelas no formato SisReN (com coluna 'Dado') neste PDF."},
        )

    df_raw = pd.DataFrame([blocos[d] for d in ordem])
    cols_limpo = ["Habilitado", "Dado"] + [c for c in cols_ordem if c in df_raw.columns]
    df_sisren = df_raw[cols_limpo].copy()

    # Converte colunas numéricas mantendo colunas de identificação como texto
    cols_txt_sis = {"Habilitado", "Dado", "Endereço", "Complemento", "Bairro", "Informante", "Telefone", "Cidade", "UF", "Tipologia"}
    for c in df_sisren.columns:
        if c not in cols_txt_sis:
            s_num = _normalizar_num_ptbr(df_sisren[c])
            if s_num.notna().mean() >= 0.5:
                df_sisren[c] = s_num

    # Garante ordem padrão SisReN: Habilitado, Dado, Endereço, Complemento, Bairro, Informante, Telefone, Variáveis..., Valor Unitário
    cols_id_ord = [c for c in ["Habilitado", "Dado", "Endereço", "Complemento", "Bairro", "Informante", "Telefone"] if c in df_sisren.columns]
    col_vu_s = next((c for c in df_sisren.columns if "VALOR UNIT" in c.upper()), None)
    cols_vars_ord = [c for c in df_sisren.columns if c not in cols_id_ord and c != col_vu_s]
    ordem_final_sis = cols_id_ord + cols_vars_ord + ([col_vu_s] if col_vu_s else [])
    df_sisren = df_sisren[ordem_final_sis].reset_index(drop=True)

    # Gera também a versão completa da Planilha-Mãe (sem a coluna Dado para não poluir variáveis)
    df_para_mae = df_sisren.drop(columns=["Dado"], errors="ignore").copy()
    df_mae = padronizar_para_planilha_mae(
        df_para_mae,
        cidade_default=cidade_default,
        tipologia_default=tipologia_default,
        origem_default="PDF SisReN",
    )
    df_mae.attrs["vars_desabilitadas_ast"] = list(vars_ast)

    n_total = len(df_sisren)
    n_desab = int((~df_sisren["Habilitado"]).sum())
    info = {
        "sucesso": True,
        "metodo": metodo,
        "n_total": n_total,
        "n_habilitados": n_total - n_desab,
        "n_desabilitados": n_desab,
        "dados_desabilitados": df_sisren.loc[~df_sisren["Habilitado"], "Dado"].tolist(),
        "vars_desabilitadas_ast": list(vars_ast),
        "colunas_extraidas": list(df_sisren.columns),
    }
    return df_mae, df_sisren, info


def gerar_excel_de_pdf_sisren(df_sisren, df_mae=None):
    """Exporta o PDF do SisReN reconstruído em Excel estilizado (Aba 1: Colar SisReN | Aba 2: Planilha-Mãe)."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_sisren.to_excel(writer, sheet_name="1_Dados_SisReN_Organizados", index=False)
        if df_mae is not None and len(df_mae) > 0:
            df_mae.to_excel(writer, sheet_name="2_Planilha_Mae_Completa", index=False)
        _estilizar_planilha_openpyxl(writer.book)
    return buf.getvalue()


def _parse_float_seguro(val):
    """Converte '113,72 m²', '1.120,50', 113.72 etc. em float válido ou None."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return None if pd.isna(val) else float(val)
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "null", "n/d"):
        return None
    m = re.search(r"-?\d[\d.,]*", s)
    if not m:
        return None
    num_s = m.group(0)
    try:
        if "," in num_s and "." in num_s:
            if num_s.rfind(",") > num_s.rfind("."):
                return float(num_s.replace(".", "").replace(",", "."))
            return float(num_s.replace(",", ""))
        if "," in num_s:
            return float(num_s.replace(",", "."))
        parts = num_s.split(".")
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
            return float("".join(parts))
        return float(num_s)
    except Exception:
        return None


def _enriquecer_extracao_pdf_rascunho(dados_ia, pdf_bytes=None):
    """
    Reforça a leitura do rascunho PDF com regex determinístico para áreas (ex.: 113,72 m²)
    e aplica trava técnica CAIXA/Ross-Heidecke: imóvel com idade >= 3 anos não recebe Conservação 6 (Novo)
    a menos que conste explicitamente reforma total recente.
    """
    d = dict(dados_ia) if isinstance(dados_ia, dict) else {}
    avisos = []
    txt_pdf = _extrair_texto_pdf_bytes(pdf_bytes, max_chars=25000) if pdf_bytes else ""

    # 1. Reforço de área construída / privativa / total via regex no texto do PDF se faltou ou veio 100 genérico
    ar_atual = None
    for k_ar in ("area_privativa", "area_total", "area_construida", "area_edificada", "area"):
        v_p = _parse_float_seguro(d.get(k_ar))
        if v_p is not None and v_p > 5:
            ar_atual = v_p
            break

    if txt_pdf and (ar_atual is None or abs(ar_atual - 100.0) < 1e-6):
        padroes_area = [
            r"(?:área|area)\s*(?:constru[ií]da|edificada|privativa|total\s*constru[ií]da|averbada|principal)[^\d\n]{0,35}(\d{1,4}[.,]\d{1,2})",
            r"(?:área|area)\s*(?:total)[^\d\n]{0,25}(\d{1,4}[.,]\d{1,2})\s*m",
        ]
        for pat in padroes_area:
            m = re.search(pat, txt_pdf, flags=re.IGNORECASE)
            if m:
                v_rx = _parse_float_seguro(m.group(1))
                if v_rx and 15.0 <= v_rx <= 5000.0:
                    d["area_total"] = v_rx
                    d["area_construida"] = v_rx
                    ar_atual = v_rx
                    break

    # 2. Reforço de área de terreno via regex
    if txt_pdf and _parse_float_seguro(d.get("area_terreno")) is None:
        m_t = re.search(r"(?:área|area)\s*(?:do\s*)?(?:terreno|lote)[^\d\n]{0,30}(\d{1,5}(?:[.,]\d{1,2})?)", txt_pdf, flags=re.IGNORECASE)
        if m_t:
            v_tr = _parse_float_seguro(m_t.group(1))
            if v_tr and 20.0 <= v_tr <= 50000.0:
                d["area_terreno"] = v_tr

    # 3. Reforço de idade aparente (ex.: "10 anos", "idade aparente: 10")
    idade = _parse_float_seguro(d.get("idade_aparente") or d.get("idade"))
    if idade is None and txt_pdf:
        m_id = re.search(r"idade\s*(?:aparente|real|estimada)?[^\d\n]{0,20}(\d{1,2})\s*(?:anos?)?", txt_pdf, flags=re.IGNORECASE)
        if m_id:
            idade = _parse_float_seguro(m_id.group(1))
            if idade is not None:
                d["idade_aparente"] = idade

    # 4. Trava técnica de Estado de Conservação (CAIXA / Ross-Heidecke)
    cons = _parse_float_seguro(d.get("estado_conservacao") or d.get("conservacao"))
    txt_check = (txt_pdf + " " + json.dumps(d, ensure_ascii=False)).lower()
    reforma_total = any(k in txt_check for k in ("recem reformad", "recém reformad", "reforma total", "totalmente reformad", "imovel novo", "imóvel novo"))
    if idade is not None and idade >= 3:
        if cons is None or cons >= 6:
            if not reforma_total:
                d["estado_conservacao"] = 5
                avisos.append(
                    f"Trava técnica aplicada: imóvel com **idade aparente de {int(round(idade))} anos** não foi classificado como 6 (Novo); "
                    "ajustado automaticamente para **5 (Bom)** (você pode revisar na Etapa 4)."
                )

    return d, avisos


def sugerir_valor_avaliando_por_coluna(col_name, df_trab, dados_ia, meta=None):
    """
    Preenche o campo do avaliando na Etapa 4 priorizando:
    1) Área Principal confirmada pelo avaliador na Etapa 2 (para colunas de Área Total/Privativa/Construída)
    2) Relação Terreno/Construção calculada se houver Área Terreno e Área Principal
    3) Campos extraídos do rascunho pela IA (com trava de idade vs. conservação 6=Novo)
    4) Mediana da amostra (limitando Conservação em 5 se idade >= 3 anos).
    """
    c_up = col_name.upper()
    meta = meta or {}
    d_ia = dados_ia if isinstance(dados_ia, dict) else {}

    # 1) Área Principal confirmada na Etapa 2 tem prioridade absoluta para colunas de área construída/total/privativa
    if (
        any(k in c_up for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL", "ÁREA CONSTR", "AREA CONSTR"))
        and "TERR" not in c_up
        and "RELA" not in c_up
    ):
        ar_meta = _parse_float_seguro(meta.get("area_principal"))
        if ar_meta is not None and ar_meta > 0:
            return round(ar_meta, 2)

    # 2) Relação Terreno/Construção calculada automaticamente se temos terreno + área principal
    if "RELA" in c_up and ("TERR" in c_up or "CONSTR" in c_up):
        ar_terr = _parse_float_seguro(d_ia.get("area_terreno"))
        ar_meta = _parse_float_seguro(meta.get("area_principal"))
        if ar_terr and ar_meta and ar_meta > 0:
            return round(ar_terr / ar_meta, 3)

    # 2.5) Setor Urbano: prioriza Modo Por Cidade ou Tabela Oficial por Bairro (nunca a mediana geral da amostra!)
    if "SETOR" in c_up:
        if st.session_state.get("modo_setor_urbano") == "Por Cidade":
            mapa_c = st.session_state.get("mapa_setor_cidades") or {}
            cid_av_n = _norm_cidade_setor(meta.get("cidade") or "")
            for c_k, v_k in mapa_c.items():
                if _norm_cidade_setor(c_k) == cid_av_n:
                    return float(v_k)
        else:
            tab_s = st.session_state.get("tabela_setor_urbano_df")
            s_hit, _ = buscar_setor_bairro_na_tabela(tab_s, meta.get("cidade") or "", meta.get("bairro") or "")
            if s_hit is not None:
                return float(s_hit)
            if "Bairro" in df_trab.columns and str(meta.get("bairro") or "").strip():
                bn_av = _norm_bairro_setor(meta.get("bairro"))
                m_b = df_trab["Bairro"].apply(_norm_bairro_setor) == bn_av
                if m_b.any():
                    s_b_vals = pd.to_numeric(_normalizar_num_ptbr(df_trab.loc[m_b, col_name]), errors="coerce").dropna()
                    if len(s_b_vals) > 0:
                        return round(float(s_b_vals.mode().iloc[0]), 2)

    # 2.6) Renda Censitária (IBGE): prioriza renda obtida do KML para o avaliando, depois mediana do mesmo bairro
    if "RENDA" in c_up:
        r_kml = _parse_float_seguro(meta.get("renda_ibge_kml"))
        if r_kml is not None and r_kml > 0:
            return round(r_kml, 2)
        if "Bairro" in df_trab.columns and str(meta.get("bairro") or "").strip():
            bn_av = _norm_bairro_setor(meta.get("bairro"))
            m_b = df_trab["Bairro"].apply(_norm_bairro_setor) == bn_av
            if m_b.any():
                r_b_vals = pd.to_numeric(_normalizar_num_ptbr(df_trab.loc[m_b, col_name]), errors="coerce").dropna()
                if len(r_b_vals) > 0:
                    return round(float(r_b_vals.median()), 2)

    idade_ia = _parse_float_seguro(d_ia.get("idade_aparente") or d_ia.get("idade"))

    if d_ia:
        mapa_ia = [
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
                    v_ok = _parse_float_seguro(d_ia.get(ki))
                    if v_ok is not None:
                        if "CONSERV" in c_up and idade_ia is not None and idade_ia >= 3 and v_ok >= 6:
                            return 5.0
                        return round(v_ok, 2)

    med = pd.to_numeric(_normalizar_num_ptbr(df_trab[col_name]), errors="coerce").median()
    val_med = round(float(med), 2) if pd.notna(med) else 0.0
    # Se caiu na mediana da amostra para Conservação mas sabemos que imóvel tem >= 3 anos, não sugerir 6 (Novo)
    if "CONSERV" in c_up and idade_ia is not None and idade_ia >= 3 and val_med >= 6:
        return 5.0
    return val_med


def analisar_aderencia_mercado_web(
    api_key,
    meta,
    valor_calculo,
    vu_calculo,
    valor_compra_venda,
    valor_financiado=0.0,
    arbitrio_inf=0.0,
    arbitrio_sup=0.0,
    av_valores=None,
):
    """
    Pesquisa anúncios semelhantes na região via Gemini + Google Search para gerar
    uma justificativa técnica fundamentada comparando o Valor de Compra & Venda com o Valor do Cálculo.
    """
    from google.genai import types

    area = float(meta.get("area_principal") or 100.0)
    vu_cv = (valor_compra_venda / area) if area > 0 else 0.0
    dif_rs = valor_compra_venda - valor_calculo
    dif_pct = ((valor_compra_venda - valor_calculo) / valor_calculo) * 100.0 if valor_calculo > 0 else 0.0
    local = " — ".join([x for x in [meta.get("bairro"), meta.get("cidade")] if str(x or "").strip()])

    prompt_ad = f"""
Você é um Engenheiro de Avaliações Sênior (ABNT NBR 14.653-2 e normativos CAIXA).
Precisamos de uma **Justificativa Técnica Fundamentada com Pesquisa de Mercado na Web** para explicar a aderência (ou divergência) entre o **Valor de Compra & Venda** e o **Valor Calculado pelo Modelo Estatístico**.

DADOS DO IMÓVEL AVALIANDO:
- Endereço: {meta.get('endereco') or 'Não informado'}
- Bairro / Cidade: {local or 'Não informado'}
- Tipologia: {meta.get('tipologia') or 'Casa'}
- Área Principal: {area:.2f} m²
- Variáveis do Avaliando: {json.dumps(av_valores or {}, ensure_ascii=False)}

COMPARATIVO DE VALORES:
- Valor Total Compra & Venda: {fmt_moeda_ptbr(valor_compra_venda)} ({fmt_moeda_ptbr(vu_cv)}/m²)
- Valor Total do Cálculo (Mediana): {fmt_moeda_ptbr(valor_calculo)} ({fmt_moeda_ptbr(vu_calculo)}/m²)
- Campo de Arbítrio (±15%): {fmt_moeda_ptbr(arbitrio_inf)} a {fmt_moeda_ptbr(arbitrio_sup)}
- Diferença (C&V vs. Cálculo): {fmt_moeda_ptbr(dif_rs)} ({dif_pct:+.1f}%)
- Valor Proposto a Financiar: {fmt_moeda_ptbr(valor_financiado) if valor_financiado > 0 else 'Não informado'}

TAREFA OBRIGATÓRIA:
1. Use a busca na internet (Google Search) para localizar anúncios atuais de imóveis semelhantes (mesma tipologia, bairro/região e faixa de área) em imobiliárias locais e portais (ZAP, VivaReal, OLX, Imovelweb, Chaves na Mão).
2. Apresente uma **tabela Markdown** com os imóveis comparáveis encontrados (Bairro/Rua, Área m², Valor Total, R$/m², Fonte/Imobiliária).
3. Elabore uma **Justificativa Técnica Fundamentada (pronta para constar no laudo ou parecer)** analisando:
   - O valor de Compra & Venda ({fmt_moeda_ptbr(valor_compra_venda)}) está compatível, acima ou abaixo dos anúncios semelhantes da região?
   - O valor do cálculo ({fmt_moeda_ptbr(valor_calculo)}) reflete adequadamente o mercado ou há fatores (ex.: área construída, terreno, padrão, conservação, benfeitorias não captadas ou fator oferta ~5%–10%) que explicam a diferença de {dif_pct:+.1f}%?
   - Recomendação objetiva para o avaliador (manter o valor do modelo, usar o campo de arbítrio, ou revisar variáveis/amostras).
"""

    resp, _mod_ad, usou_web, aviso = _chamar_gemini_inteligente(
        api_key=api_key,
        contents=prompt_ad,
        tipo_tarefa="profundo",
        usar_web=True,
        temperature=0.2,
    )

    texto = getattr(resp, "text", "") or ""
    fontes = []
    try:
        cand = resp.candidates[0]
        gm = getattr(cand, "grounding_metadata", None)
        chunks = getattr(gm, "grounding_chunks", None) or []
        vistos = set()
        for ch in chunks:
            web = getattr(ch, "web", None)
            if web:
                uri = getattr(web, "uri", "")
                title = getattr(web, "title", "") or uri
                if uri and uri not in vistos:
                    vistos.add(uri)
                    fontes.append({"titulo": title, "url": uri})
    except Exception:
        pass

    return {"texto_md": texto, "fontes": fontes, "usou_web": usou_web, "aviso": aviso}


def estimar_referencia_local_amostra(df_base, meta, av_valores, col_y):
    """
    Calcula imediatamente uma estimativa de referência a partir dos imóveis mais assemelhados
    da própria base ativa (mesmo bairro/padrão/faixa de área ±35%), servindo tanto como
    trava de sanidade contra explosões matemáticas (ex.: 1/y) quanto como referência instantânea.
    """
    if df_base is None or len(df_base) == 0 or not col_y or col_y not in df_base.columns:
        return None
    df = df_base.copy()
    vu = _normalizar_num_ptbr(df[col_y])
    df["_vu_ref"] = vu
    df = df[df["_vu_ref"].notna() & (df["_vu_ref"] > 0)].copy()
    if len(df) == 0:
        return None

    area_av = float(meta.get("area_principal") or 0.0)
    bai_av = _norm_cmp_texto(meta.get("bairro") or "")
    av_vals = av_valores or {}

    # Extrai padrão do avaliando se disponível
    pad_av = None
    for k, v in av_vals.items():
        if "PADR" in str(k).upper() and v is not None:
            pad_av = float(v)
            break

    col_area = next(
        (c for c in df.columns if any(k in c.upper() for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL")) and "TERR" not in c.upper() and "RELA" not in c.upper()),
        None,
    )
    col_pad = next((c for c in df.columns if "PADR" in c.upper()), None)
    col_bai = next((c for c in df.columns if c.upper() == "BAIRRO"), None)

    # Calcula distância de similaridade por linha
    dist = pd.Series(0.0, index=df.index)
    if col_pad and pad_av is not None:
        s_pad = _normalizar_num_ptbr(df[col_pad])
        dist += (s_pad.fillna(pad_av) - pad_av).abs() * 3.0
    if col_area and area_av > 0:
        s_ar = _normalizar_num_ptbr(df[col_area])
        rel_ar = ((s_ar.fillna(area_av) - area_av).abs() / max(area_av, 1.0)).clip(0, 3.0)
        dist += rel_ar * 2.0
    if col_bai and bai_av:
        m_bai = df[col_bai].apply(_norm_cmp_texto) == bai_av
        dist += np.where(m_bai, 0.0, 1.2)

    df["_sim_dist"] = dist
    df_top = df.sort_values("_sim_dist").head(min(10, max(5, len(df) // 3)))
    vu_vals = df_top["_vu_ref"].values.astype(float)
    vu_med = float(np.median(vu_vals))
    vu_min = float(np.percentile(vu_vals, 20))
    vu_max = float(np.percentile(vu_vals, 80))

    return {
        "fonte": f"Base Local ({len(df_top)} imóveis mais assemelhados)",
        "n_comp": int(len(df_top)),
        "vu_min": round(vu_min, 2),
        "vu_medio": round(vu_med, 2),
        "vu_max": round(vu_max, 2),
        "valor_total_min": round(vu_min * area_av, 2) if area_av > 0 else 0.0,
        "valor_total_medio": round(vu_med * area_av, 2) if area_av > 0 else 0.0,
        "valor_total_max": round(vu_max * area_av, 2) if area_av > 0 else 0.0,
    }


def estimar_valor_mercado_regional_web(api_key, meta, av_valores=None):
    """
    Consulta anúncios reais de imóveis assemelhados na região via Gemini + Google Search
    para gerar uma Estimativa Independente de Mercado Regional (R$/m² e Valor Total)
    e compará-la ao valor do cálculo estatístico.
    """
    area = float(meta.get("area_principal") or 100.0)
    cidade = str(meta.get("cidade") or "").strip()
    bairro = str(meta.get("bairro") or "").strip()
    tipologia = str(meta.get("tipologia") or "Casa").strip()
    local = " — ".join([x for x in [bairro, cidade] if x]) or "região informada"

    # Monta resumo legível das características do imóvel avaliando
    caracs = []
    for k, v in (av_valores or {}).items():
        if k != "AREA_PRINCIPAL" and v is not None:
            caracs.append(_explicar_indice_variavel(k, float(v)))
    caracs_str = ", ".join(caracs) if caracs else "padrão normal"

    prompt_mkt = f"""
Você é um Perito Avaliador de Imóveis (ABNT NBR 14.653-2 / CAIXA).
Faça uma **CONSULTA INDEPENDENTE DE MERCADO NA INTERNET (Google Search)** buscando imóveis reais à venda ASSEMELHADOS ao avaliando abaixo na mesma região/bairro (e bairros vizinhos equivalentes se necessário), em imobiliárias locais e portais (ZAP, VivaReal, OLX, Imovelweb, Chaves na Mão).

IMÓVEL AVALIANDO:
- Tipologia: {tipologia}
- Endereço / Bairro / Cidade: {meta.get('endereco') or ''} — {local}
- Área Principal: {area:.2f} m²
- Características: {caracs_str}

REGRAS ESTRITAS:
1. Busque de 5 a 10 anúncios reais assemelhados (mesma tipologia, faixa de área próxima a {area:.0f} m² e padrão compatível).
2. Aplique mentalmente um fator de elasticidade de oferta prudente (~5% a 10% sobre anúncios de oferta) para estimar o **valor provável de mercado** (R$/m² e Valor Total para {area:.2f} m²).
3. Retorne SOMENTE um bloco JSON válido delimitado por ```json e ``` no formato exato:
```json
{{
  "vu_mercado_min": 0.0,
  "vu_mercado_medio": 0.0,
  "vu_mercado_max": 0.0,
  "valor_total_mercado_min": 0.0,
  "valor_total_mercado_medio": 0.0,
  "valor_total_mercado_max": 0.0,
  "resumo_tecnico": "Resumo objetivo (2 a 4 linhas) explicando a faixa de R$/m² encontrada nos anúncios assemelhados da região.",
  "assemelhados": [
    {{
      "Bairro / Referência": "",
      "Tipologia": "{tipologia}",
      "Área (m²)": 0.0,
      "Valor Anúncio (R$)": 0.0,
      "R$/m²": 0.0,
      "Fonte / Imobiliária": ""
    }}
  ]
}}
```
"""
    resp, mod_usado, usou_web, aviso = _chamar_gemini_inteligente(
        api_key=api_key,
        contents=prompt_mkt,
        tipo_tarefa="profundo",
        usar_web=True,
        temperature=0.15,
    )
    txt = getattr(resp, "text", "") or ""
    dados = _extrair_json_bloco(txt)

    fontes = []
    try:
        cand = resp.candidates[0]
        gm = getattr(cand, "grounding_metadata", None)
        chunks = getattr(gm, "grounding_chunks", None) or []
        vistos = set()
        for ch in chunks:
            web = getattr(ch, "web", None)
            if web:
                uri = getattr(web, "uri", "")
                title = getattr(web, "title", "") or uri
                if uri and uri not in vistos:
                    vistos.add(uri)
                    fontes.append({"titulo": title, "url": uri})
    except Exception:
        pass

    assem = dados.get("assemelhados") or []
    vu_med = _parse_float_seguro(dados.get("vu_mercado_medio")) or 0.0
    vu_min = _parse_float_seguro(dados.get("vu_mercado_min")) or 0.0
    vu_max = _parse_float_seguro(dados.get("vu_mercado_max")) or 0.0

    # Se o JSON veio com assemelhados mas sem vu_medio, calcula a mediana diretamente
    if vu_med <= 0 and assem:
        vus_a = []
        for it in assem:
            v_u = _parse_float_seguro(it.get("R$/m²"))
            if v_u and v_u > 0:
                vus_a.append(v_u)
            else:
                vt_i = _parse_float_seguro(it.get("Valor Anúncio (R$)"))
                ar_i = _parse_float_seguro(it.get("Área (m²)"))
                if vt_i and ar_i and ar_i > 0:
                    vus_a.append(vt_i / ar_i)
        if vus_a:
            vu_med = round(float(np.median(vus_a)) * 0.95, 2)  # Fator oferta 5%
            vu_min = round(float(np.min(vus_a)) * 0.92, 2)
            vu_max = round(float(np.max(vus_a)) * 0.98, 2)

    v_tot_med = _parse_float_seguro(dados.get("valor_total_mercado_medio")) or (round(vu_med * area, 2) if vu_med > 0 else 0.0)
    v_tot_min = _parse_float_seguro(dados.get("valor_total_mercado_min")) or (round(vu_min * area, 2) if vu_min > 0 else 0.0)
    v_tot_max = _parse_float_seguro(dados.get("valor_total_mercado_max")) or (round(vu_max * area, 2) if vu_max > 0 else 0.0)

    # Garante coerência se valor_total_mercado_medio divergir grosseiramente de vu_med * area
    if vu_med > 0 and area > 0 and (v_tot_med <= 0 or abs(v_tot_med - vu_med * area) / (vu_med * area) > 0.25):
        v_tot_med = round(vu_med * area, 2)
        if vu_min > 0:
            v_tot_min = round(vu_min * area, 2)
        if vu_max > 0:
            v_tot_max = round(vu_max * area, 2)

    return {
        "sucesso": vu_med > 0,
        "vu_min": round(vu_min, 2),
        "vu_medio": round(vu_med, 2),
        "vu_max": round(vu_max, 2),
        "valor_total_min": round(v_tot_min, 2),
        "valor_total_medio": round(v_tot_med, 2),
        "valor_total_max": round(v_tot_max, 2),
        "resumo_tecnico": str(dados.get("resumo_tecnico") or "").strip(),
        "assemelhados": assem,
        "fontes": fontes,
        "usou_web": usou_web,
        "modelo": mod_usado,
        "aviso": aviso,
    }


# ==============================================================================
# CONECTOR GOOGLE DRIVE (OAUTH 2.0 COM ESCOLHA DE CONTA + FALLBACK SERVICE ACCOUNT)
# ==============================================================================
OAUTH_SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/userinfo.email",
]


def _obter_config_oauth():
    if not hasattr(st, "secrets"):
        return None, None, "https://avaliapro.streamlit.app/"
    cid = st.secrets.get("GOOGLE_CLIENT_ID", "")
    csec = st.secrets.get("GOOGLE_CLIENT_SECRET", "")
    ruri = st.secrets.get("GOOGLE_REDIRECT_URI", "https://avaliapro.streamlit.app/")
    return cid, csec, ruri


EMAILS_EMPRESA_PADRAO = {"valiantservicosdeengenharia@gmail.com"}


def _obter_emails_empresa_autorizados():
    """Retorna o conjunto de e-mails Google autorizados a usar a chave paga da empresa nos Secrets."""
    autorizados = set(EMAILS_EMPRESA_PADRAO)
    if hasattr(st, "secrets") and "EMPRESA_EMAILS_AUTORIZADOS" in st.secrets:
        raw = st.secrets["EMPRESA_EMAILS_AUTORIZADOS"]
        if isinstance(raw, (list, tuple, set)):
            itens = raw
        else:
            itens = re.split(r"[,;\n]+", str(raw))
        custom = {str(e).strip().lower() for e in itens if str(e).strip()}
        if custom:
            autorizados = custom
    return autorizados


def _usuario_eh_empresa():
    """Retorna True somente se o usuário estiver autenticado no Drive com um e-mail autorizado da empresa."""
    if st.session_state.get("drive_creds") is None:
        return False
    email_logado = str(st.session_state.get("drive_email") or "").strip().lower()
    if not email_logado:
        return False
    return email_logado in _obter_emails_empresa_autorizados()


COOKIE_DRIVE_NOME = "avaliapro_drive_tok"


def _cookie_criptografar(dados_dict, segredo):
    """Criptografa e assina (HMAC-SHA256) o token para salvar apenas no navegador do próprio usuário."""
    if not segredo:
        return ""
    raw = json.dumps(dados_dict, separators=(",", ":")).encode("utf-8")
    nonce = os.urandom(16)
    key = hashlib.sha256(("enc:" + segredo).encode("utf-8")).digest()
    mac_key = hashlib.sha256(("mac:" + segredo).encode("utf-8")).digest()
    stream = bytearray()
    ctr = 0
    while len(stream) < len(raw):
        stream.extend(hashlib.sha256(key + nonce + ctr.to_bytes(4, "big")).digest())
        ctr += 1
    ct = bytes(a ^ b for a, b in zip(raw, stream[: len(raw)]))
    tag = hmac.new(mac_key, nonce + ct, hashlib.sha256).digest()[:16]
    return base64.urlsafe_b64encode(nonce + tag + ct).decode("ascii")


def _cookie_descriptografar(token_b64, segredo):
    """Valida a assinatura e descriptografa o cookie do navegador."""
    if not token_b64 or not segredo:
        return None
    try:
        blob = base64.urlsafe_b64decode(token_b64.encode("ascii"))
        if len(blob) < 33:
            return None
        nonce, tag, ct = blob[:16], blob[16:32], blob[32:]
        key = hashlib.sha256(("enc:" + segredo).encode("utf-8")).digest()
        mac_key = hashlib.sha256(("mac:" + segredo).encode("utf-8")).digest()
        expected = hmac.new(mac_key, nonce + ct, hashlib.sha256).digest()[:16]
        if not hmac.compare_digest(tag, expected):
            return None
        stream = bytearray()
        ctr = 0
        while len(stream) < len(ct):
            stream.extend(hashlib.sha256(key + nonce + ctr.to_bytes(4, "big")).digest())
            ctr += 1
        raw = bytes(a ^ b for a, b in zip(ct, stream[: len(ct)]))
        return json.loads(raw.decode("utf-8"))
    except Exception:
        return None


def _injetar_js_cookie_drive():
    """Executa no navegador a gravação ou remoção do cookie criptografado do Drive (somente neste navegador)."""
    acao = st.session_state.pop("_drive_cookie_action", None)
    if not acao:
        return
    if acao == "set":
        val = st.session_state.pop("_drive_cookie_val", "")
        if val:
            js = f"""
            <script>
            try {{
                var c = "{COOKIE_DRIVE_NOME}=" + encodeURIComponent("{val}") + "; path=/; max-age=2592000; SameSite=Lax; Secure";
                window.parent.document.cookie = c;
            }} catch(e) {{
                document.cookie = "{COOKIE_DRIVE_NOME}=" + encodeURIComponent("{val}") + "; path=/; max-age=2592000; SameSite=Lax";
            }}
            </script>
            """
            components.html(js, height=0, width=0)
    elif acao == "clear":
        js = f"""
        <script>
        try {{
            window.parent.document.cookie = "{COOKIE_DRIVE_NOME}=; path=/; max-age=0; SameSite=Lax; Secure";
            window.parent.document.cookie = "{COOKIE_DRIVE_NOME}=; path=/; max-age=0; SameSite=Lax";
        }} catch(e) {{
            document.cookie = "{COOKIE_DRIVE_NOME}=; path=/; max-age=0; SameSite=Lax";
        }}
        </script>
        """
        components.html(js, height=0, width=0)


def restaurar_sessao_drive_cookie():
    """Restaura automaticamente o login do Google Drive a partir do cookie do navegador do usuário."""
    if not DRIVE_LIBS_OK:
        return
    if st.session_state.get("drive_creds") is not None:
        return
    if st.session_state.get("_drive_desconectado_manual"):
        return
    cid, csec, _ = _obter_config_oauth()
    if not cid or not csec:
        return
    try:
        cookies = getattr(st, "context", None)
        cookies = getattr(cookies, "cookies", None) if cookies is not None else None
        if not cookies or COOKIE_DRIVE_NOME not in cookies:
            return
        raw_val = urllib.parse.unquote(str(cookies.get(COOKIE_DRIVE_NOME) or ""))
        dados = _cookie_descriptografar(raw_val, csec)
        if not dados or not dados.get("refresh_token"):
            return
        creds = OAuthCredentials(
            token=None,
            refresh_token=dados["refresh_token"],
            token_uri="https://oauth2.googleapis.com/token",
            client_id=cid,
            client_secret=csec,
            scopes=OAUTH_SCOPES,
        )
        creds.refresh(GoogleAuthRequest())
        st.session_state["drive_creds"] = creds
        st.session_state["drive_email"] = dados.get("email", "Conta Google conectada")
    except Exception:
        # Refresh token expirou (ex.: 7 dias no modo Em teste) -> limpa o cookie para evitar novas tentativas
        st.session_state["_drive_cookie_action"] = "clear"


def gerar_url_login_google():
    cid, _, ruri = _obter_config_oauth()
    if not cid:
        return None
    params = {
        "client_id": cid,
        "redirect_uri": ruri,
        "response_type": "code",
        "scope": " ".join(OAUTH_SCOPES),
        "access_type": "offline",
        "prompt": "select_account consent",
    }
    return "https://accounts.google.com/o/oauth2/v2/auth?" + urllib.parse.urlencode(params)


def processar_retorno_oauth():
    """Captura o ?code= retornado pelo Google após escolher a conta, salva a sessão e grava cookie no navegador."""
    if not DRIVE_LIBS_OK:
        return
    qp = st.query_params
    if "code" not in qp:
        return
    auth_code = qp["code"]
    cid, csec, ruri = _obter_config_oauth()
    if not cid or not csec:
        return
    try:
        payload = urllib.parse.urlencode({
            "code": auth_code,
            "client_id": cid,
            "client_secret": csec,
            "redirect_uri": ruri,
            "grant_type": "authorization_code",
        }).encode("utf-8")
        req = urllib.request.Request(
            "https://oauth2.googleapis.com/token",
            data=payload,
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=20) as resp:
            tok = json.loads(resp.read().decode("utf-8"))

        creds = OAuthCredentials(
            token=tok.get("access_token"),
            refresh_token=tok.get("refresh_token"),
            token_uri="https://oauth2.googleapis.com/token",
            client_id=cid,
            client_secret=csec,
            scopes=OAUTH_SCOPES,
        )
        st.session_state["drive_creds"] = creds
        st.session_state["_drive_desconectado_manual"] = False

        # Busca o e-mail da conta conectada para exibir na tela
        try:
            u_req = urllib.request.Request(
                "https://www.googleapis.com/oauth2/v2/userinfo",
                headers={"Authorization": f"Bearer {creds.token}"},
            )
            with urllib.request.urlopen(u_req, timeout=10) as u_resp:
                u_info = json.loads(u_resp.read().decode("utf-8"))
                st.session_state["drive_email"] = u_info.get("email", "Conta Google conectada")
        except Exception:
            st.session_state["drive_email"] = "Conta Google conectada"

        # Salva o refresh_token criptografado em cookie deste navegador (mantém logado ao sair e voltar)
        if tok.get("refresh_token"):
            c_val = _cookie_criptografar(
                {"refresh_token": tok["refresh_token"], "email": st.session_state["drive_email"]},
                csec,
            )
            st.session_state["_drive_cookie_val"] = c_val
            st.session_state["_drive_cookie_action"] = "set"

        st.query_params.clear()
        st.session_state["oauth_msg_ok"] = f"Google Drive conectado na conta: **{st.session_state['drive_email']}**"
    except Exception as exc:
        st.query_params.clear()
        st.session_state["oauth_msg_err"] = f"Não foi possível concluir o login do Google Drive: {exc}"


def obter_servico_drive():
    """Retorna cliente do Google Drive usando a conta logada (OAuth) ou fallback Service Account."""
    if not DRIVE_LIBS_OK:
        return None, "Bibliotecas do Google Drive ainda não instaladas no requirements.txt."

    # 1) Prioridade: Conta Google escolhida pelo usuário via OAuth 2.0
    creds = st.session_state.get("drive_creds")
    if creds is not None:
        try:
            if creds.expired and creds.refresh_token:
                creds.refresh(GoogleAuthRequest())
                st.session_state["drive_creds"] = creds
            service = build("drive", "v3", credentials=creds, cache_discovery=False)
            return service, None
        except Exception as exc:
            st.session_state["drive_creds"] = None
            return None, f"Sessão do Drive expirou. Clique em Conectar novamente ({exc})."

    # 2) Fallback: Service Account (se configurada)
    if hasattr(st, "secrets") and "GCP_SERVICE_ACCOUNT" in st.secrets:
        try:
            raw_info = st.secrets["GCP_SERVICE_ACCOUNT"]
            info = dict(raw_info) if not isinstance(raw_info, str) else json.loads(raw_info)
            sa_creds = service_account.Credentials.from_service_account_info(
                info, scopes=["https://www.googleapis.com/auth/drive"]
            )
            service = build("drive", "v3", credentials=sa_creds, cache_discovery=False)
            return service, None
        except Exception as exc:
            return None, f"Erro ao autenticar via Conta de Serviço: {exc}"

    cid, csec, _ = _obter_config_oauth()
    if cid and csec:
        return None, "Clique no botão abaixo para escolher em qual conta Google criar/usar as pastas."
    return None, "Configure GOOGLE_CLIENT_ID e GOOGLE_CLIENT_SECRET nos Secrets do Streamlit."


def drive_garantir_pasta(service, nome_pasta=PASTA_DRIVE_PADRAO, parent_id=None):
    """Encontra ou cria automaticamente a pasta do AvaliaPro no Google Drive."""
    q = f"mimeType='application/vnd.google-apps.folder' and name='{nome_pasta}' and trashed=false"
    if parent_id:
        q += f" and '{parent_id}' in parents"
    resp = service.files().list(q=q, fields="files(id, name)", pageSize=10, supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
    arquivos = resp.get("files", [])
    if arquivos:
        return arquivos[0]["id"], False
    meta = {"name": nome_pasta, "mimeType": "application/vnd.google-apps.folder"}
    if parent_id:
        meta["parents"] = [parent_id]
    pasta = service.files().create(body=meta, fields="id", supportsAllDrives=True).execute()
    return pasta["id"], True


def drive_listar_planilhas(service, folder_id):
    q = f"'{folder_id}' in parents and trashed=false and (name contains '.xlsx' or mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')"
    resp = service.files().list(q=q, fields="files(id, name, modifiedTime)", orderBy="modifiedTime desc", pageSize=50, supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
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


def _sanitizar_nome_arquivo(texto, fallback="Calculo_Avaliando"):
    """Limpa endereço ou nome de cidade para virar nome de arquivo/pasta válido no Drive e Windows."""
    t = str(texto or "").strip()
    if not t:
        return fallback
    t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode("ascii")
    t = re.sub(r'[\\/:*?"<>|]+', " ", t)
    t = re.sub(r"\s+", "_", t).strip("._ ")
    return t[:110] if t else fallback


ESCALA_CONSERV_1_4_PADRAO = {
    1: ("Pequenos Reparos", 3),   # -> 3 (Reparos Importantes)
    2: ("Regular", 4),            # -> 4 (Reparos Simples)
    3: ("Bom", 5),                # -> 5 (Bom)
    4: ("Novo", 6),               # -> 6 (Novo / Reformado)
}


def minimo_micronumerosidade_nivel_nbr(n_amostras):
    """
    ABNT NBR 14.653-2 (Anexo A, item A.2.1 — Micronumerosidade por característica/nível):
      - n <= 30        -> mínimo 3 dados por característica/nível
      - 30 < n <= 100  -> mínimo 10% de n (arredondado para cima, sempre >= 3)
      - n > 100        -> mínimo 10 dados por característica/nível
    """
    n = int(n_amostras or 0)
    if n <= 30:
        return 3
    if n <= 100:
        return max(3, int(math.ceil(0.10 * n)))
    return 10


def _eh_variavel_qualitativa_micro(nome_var, serie_num=None):
    """
    Identifica variáveis sujeitas à verificação de micronumerosidade por característica/nível
    (Dicotômicas e Códigos Alocados — ex.: Estado de Conservação, Padrão, Setor Urbano, etc.).
    """
    tipo = _tipo_variavel_sisren_dea(nome_var)
    if tipo in ("Dicotômica (0/1)", "Código Alocado"):
        return True, tipo
    # Também verifica variáveis inteiras discretas de poucos níveis (ex.: Dormitórios, Vagas, Suítes) apenas para classes isoladas
    up = str(nome_var or "").upper()
    if any(k in up for k in ("DORMIT", "QUARTO", "SUIT", "SUÍT", "BANHEIR", "VAGA", "PAVIMENT")):
        return True, "Discreta"
    return False, "Quantitativa"


def verificar_micronumerosidade_niveis(df_clean, vars_x):
    """
    Verifica a micronumerosidade por nível/classe (ABNT NBR 14.653-2, Anexo A, item A.2.1)
    para todas as variáveis qualitativas (Códigos Alocados e Dicotômicas) presentes em `vars_x`.
    Retorna dicionário detalhado com `ok`, `min_nbr`, `violacoes`, `indices_isolados` e `resumo_str`.
    """
    n = len(df_clean) if df_clean is not None else 0
    if n == 0 or not vars_x:
        return {
            "ok": True,
            "ok_estrito_nbr": True,
            "min_nbr": 3,
            "violacoes": [],
            "violacoes_graves": [],
            "indices_isolados": [],
            "resumo_str": "",
        }

    min_nbr = minimo_micronumerosidade_nivel_nbr(n)
    violacoes = []
    violacoes_graves = []
    indices_iso = set()

    for v in vars_x:
        if v not in df_clean.columns:
            continue
        eh_qual, tipo_v = _eh_variavel_qualitativa_micro(v, df_clean[v])
        if not eh_qual:
            continue
        # Para variáveis discretas quantitativas (Dormitórios/Vagas), aplica apenas o piso mínimo de 3 em nível isolado;
        # Para Códigos Alocados e Dicotômicas (Conservação, Padrão, Setor, Elevador, Oferta, etc.), aplica a regra completa NBR A.2.1!
        min_var = min_nbr if tipo_v in ("Dicotômica (0/1)", "Código Alocado") else 3

        s_vals = pd.to_numeric(df_clean[v], errors="coerce").dropna()
        if len(s_vals) == 0:
            continue
        # Agrupa por valor numérico arredondado (códigos inteiros ou 2 casas)
        s_grp = s_vals.round(2)
        vc = s_grp.value_counts().sort_index()
        for nivel_val, qtd in vc.items():
            qtd_i = int(qtd)
            if qtd_i < min_var:
                niv_fmt = str(int(round(nivel_val))) if abs(float(nivel_val) - round(float(nivel_val))) < 1e-6 else f"{float(nivel_val):.2f}"
                idxs_niv = df_clean.index[s_grp.reindex(df_clean.index) == nivel_val].tolist()
                item_v = {
                    "variavel": v,
                    "tipo": tipo_v,
                    "nivel": float(nivel_val),
                    "nivel_fmt": niv_fmt,
                    "qtd": qtd_i,
                    "minimo_nbr": min_var,
                    "grave": (qtd_i < 3) or (tipo_v in ("Dicotômica (0/1)", "Código Alocado")),
                    "indices": idxs_niv,
                }
                violacoes.append(item_v)
                if item_v["grave"]:
                    violacoes_graves.append(item_v)
                    indices_iso.update(idxs_niv)

    partes_txt = [
        f"`{it['variavel']}` nível **{it['nivel_fmt']}**: {it['qtd']} dado(s) (mín. NBR: {it['minimo_nbr']})"
        for it in violacoes
    ]
    return {
        "ok": len(violacoes_graves) == 0,
        "ok_estrito_nbr": len(violacoes) == 0,
        "min_nbr": min_nbr,
        "violacoes": violacoes,
        "violacoes_graves": violacoes_graves,
        "indices_isolados": sorted(indices_iso),
        "resumo_str": " · ".join(partes_txt),
    }


def diagnosticar_escala_conservacao(df_in):
    """
    Diagnostica a coluna `Estado de Conservação` na base ativa:
      1) Detecta se a base está na escala antiga 1–4 (1 Pequenos Reparos, 2 Regular, 3 Bom, 4 Novo)
         ou misturada (maioria em 1–4 + alguns dados novos em 5–6);
      2) Verifica micronumerosidade por nível segundo NBR 14.653-2 (A.2.1);
      3) Retorna tabela de frequências para exibição clara ao usuário.
    """
    res_vazio = {
        "tem_coluna": False,
        "n_preenchidos": 0,
        "n_vazios": 0,
        "escala_suspeita_1_4": False,
        "escala_misturada": False,
        "motivo_escala": "",
        "micro_ok": True,
        "min_nbr": 3,
        "niveis_violados": [],
        "tabela_freq": [],
    }
    if df_in is None or len(df_in) == 0 or "Estado de Conservação" not in df_in.columns:
        return res_vazio

    s_c = _normalizar_num_ptbr(df_in["Estado de Conservação"])
    s_valid = s_c.dropna().round().astype(int)
    n_tot = len(df_in)
    n_pre = len(s_valid)
    n_vaz = n_tot - n_pre
    if n_pre == 0:
        res_vazio.update({"tem_coluna": True, "n_vazios": n_vaz})
        return res_vazio

    min_nbr = minimo_micronumerosidade_nivel_nbr(n_pre)
    vc = s_valid.value_counts().sort_index()
    pct_1_4 = float((s_valid <= 4).mean())
    pct_1_3 = float((s_valid <= 3).mean())
    max_v = int(s_valid.max())
    med_v = float(s_valid.median())
    n_5_6 = int((s_valid >= 5).sum())

    escala_1_4 = False
    escala_misturada = False
    motivo = ""
    if max_v <= 4 and med_v <= 3.0 and n_pre >= 4:
        escala_1_4 = True
        motivo = (
            f"Todos os {n_pre} dados de `Estado de Conservação` estão entre **1 e {max_v}** (mediana = {med_v:g}). "
            "Isso indica **escala antiga 1–4** (`1` Pequenos Reparos, `2` Regular, `3` Bom, `4` Novo) fora do padrão oficial CAIXA 1–6."
        )
    elif pct_1_4 >= 0.78 and pct_1_3 >= 0.55 and n_5_6 > 0 and n_pre >= 6:
        escala_1_4 = True
        escala_misturada = True
        motivo = (
            f"**Escala misturada detectada:** {int((s_valid <= 4).sum())} dados ({pct_1_4*100:.0f}%) estão em **1–4** (mediana = {med_v:g}, típico da escala antiga 1–4), "
            f"enquanto **{n_5_6} dado(s)** estão em **5–6** (escala CAIXA 1–6). Essa mistura distorce o modelo e causa violação de micronumerosidade!"
        )

    tab_freq = []
    niveis_viol = []
    for nota, qtd in vc.items():
        qtd_i = int(qtd)
        desc_caixa = ESCALAS_CAIXA_DESC["CONSERV"].get(int(nota), "Fora da escala")
        desc_1_4 = ESCALA_CONSERV_1_4_PADRAO.get(int(nota), ("—", None))[0]
        ok_m = qtd_i >= min_nbr
        if not ok_m:
            niveis_viol.append((int(nota), qtd_i))
        tab_freq.append({
            "Nota Atual": int(nota),
            "Qtd. Dados": qtd_i,
            "Significado Padrão CAIXA (1–6)": desc_caixa,
            "Se Escala Antiga (1–4)": desc_1_4,
            "Micronumerosidade (NBR A.2.1)": "✅ OK" if ok_m else f"🔴 Abaixo do mín. ({min_nbr})",
        })

    return {
        "tem_coluna": True,
        "n_preenchidos": n_pre,
        "n_vazios": n_vaz,
        "escala_suspeita_1_4": escala_1_4,
        "escala_misturada": escala_misturada,
        "motivo_escala": motivo,
        "micro_ok": len(niveis_viol) == 0,
        "min_nbr": min_nbr,
        "niveis_violados": niveis_viol,
        "tabela_freq": tab_freq,
    }


def converter_escala_conservacao_1_4_para_1_6(df_in, mapa_conv=None, proteger_origens_1_6=True):
    """
    Converte `Estado de Conservação` da escala antiga 1–4 para o padrão oficial CAIXA 1–6.
    Por padrão: 1 (Pequenos Reparos)->3, 2 (Regular)->4, 3 (Bom)->5, 4 (Novo)->6.
    Quando `proteger_origens_1_6=True`, preserva linhas já vindas de IA/Web/Laudos/Último Cálculo
    ou que já possuam nota 5 ou 6 para nunca converter duas vezes.
    """
    if df_in is None or len(df_in) == 0 or "Estado de Conservação" not in df_in.columns:
        return df_in, 0

    mapa = mapa_conv or {1: 3, 2: 4, 3: 5, 4: 6}
    df = df_in.copy()
    n_conv = 0
    origens_ja_1_6 = ("busca automática", "modo detetive", "último cálculo", "ultimo calculo", "revisão", "revisao", "conservação ia", "conservacao ia")

    for idx, row in df.iterrows():
        v_num = pd.to_numeric(_normalizar_num_ptbr(pd.Series([row.get("Estado de Conservação")])), errors="coerce").iloc[0]
        if pd.isna(v_num):
            continue
        v_int = int(round(float(v_num)))
        if v_int not in mapa:
            continue
        if proteger_origens_1_6:
            orig_s = str(row.get("Origem_Dado") or "").lower()
            rast_s = str(row.get("Rastreio_Detetive") or "").lower()
            if any(k in orig_s for k in origens_ja_1_6) or "conservação convertida" in rast_s or "conservação estimada" in rast_s:
                continue
        novo_v = int(mapa[v_int])
        if novo_v != v_int:
            df.at[idx, "Estado de Conservação"] = float(novo_v)
            n_conv += 1
            if "Rastreio_Detetive" in df.columns:
                df.at[idx, "Rastreio_Detetive"] = _append_rastreio(
                    df.at[idx, "Rastreio_Detetive"], f"Conservação convertida 1–4→1–6 ({v_int}→{novo_v})"
                )
    return df, n_conv


def estimar_estado_conservacao_base(
    df_in,
    api_key="",
    cidade_padrao="",
    tipologia_padrao="",
    usar_ia=True,
    converter_1_4_antes=True,
    mapa_1_4=None,
    tratar_niveis_isolados="reagrupar",  # "reagrupar" | "desabilitar" | "nenhum"
    reestimar_todos_com_ia=False,
):
    """
    Padroniza e estima `Estado de Conservação` para o padrão oficial CAIXA (1 a 6):
      1) Se detectada escala 1–4 (ou solicitado), converte 1–4 → 1–6 sem duplicar linhas já em 1–6;
      2) Estima lacunas (ou recalibra toda a base quando `reestimar_todos_com_ia=True`) usando:
         - Gemini + Google Search (se api_key disponível e usar_ia=True) analisando endereço, bairro, idade, padrão e VU relativo;
         - Fallback determinístico baseado em Idade Aparente + posição relativa do Valor Unitário dentro do mesmo Padrão/Bairro;
      3) Opcionalmente resolve violações de micronumerosidade por nível (ex.: 1 único dado com nota 6),
         reagrupando para o nível vizinho com mais dados ou desabilitando (`Habilitado = False`).
    """
    if df_in is None or len(df_in) == 0:
        return df_in, {"convertidos": 0, "estimados_ia": 0, "estimados_local": 0, "isolados_tratados": 0, "msg": "Base vazia."}

    df = df_in.copy()
    if "Estado de Conservação" not in df.columns:
        df["Estado de Conservação"] = np.nan

    n_conv = 0
    diag_ini = diagnosticar_escala_conservacao(df)
    if converter_1_4_antes and diag_ini["escala_suspeita_1_4"]:
        df, n_conv = converter_escala_conservacao_1_4_para_1_6(df, mapa_conv=mapa_1_4, proteger_origens_1_6=True)

    # Identifica linhas para estimar via IA (vazias, fora de 1..6, ou todas se reestimar_todos_com_ia=True)
    s_c = _normalizar_num_ptbr(df["Estado de Conservação"])
    idxs_alvo = []
    for idx in df.index:
        v_cur = s_c.loc[idx]
        if reestimar_todos_com_ia or pd.isna(v_cur) or float(v_cur) < 1 or float(v_cur) > 6:
            idxs_alvo.append(idx)

    n_ia = 0
    if usar_ia and api_key and idxs_alvo:
        # Calcula mediana de VU da base para contextualizar a IA sobre imóveis reformados/novos vs. antigos
        vu_ser = _normalizar_num_ptbr(df["Valor Unitário (R$/m²)"]) if "Valor Unitário (R$/m²)" in df.columns else pd.Series(dtype=float)
        vu_med_base = float(vu_ser.median()) if len(vu_ser.dropna()) > 0 else 0.0

        lote_tam = 10
        for start in range(0, min(len(idxs_alvo), 60), lote_tam):
            lote_ids = idxs_alvo[start : start + lote_tam]
            itens_p = []
            for lid in lote_ids:
                r = df.loc[lid]
                itens_p.append({
                    "linha_id": int(lid),
                    "endereco": str(r.get("Endereço", "")),
                    "bairro": str(r.get("Bairro", "")),
                    "cidade": str(r.get("Cidade", "") or cidade_padrao),
                    "tipologia": str(r.get("Tipologia", "") or tipologia_padrao),
                    "idade_aparente": None if pd.isna(r.get("Idade Aparente")) else float(r.get("Idade Aparente")),
                    "padrao_acabamento": None if pd.isna(r.get("Padrão de Acabamento")) else float(r.get("Padrão de Acabamento")),
                    "area_total": None if pd.isna(r.get("Área Total (m²)")) else float(r.get("Área Total (m²)")),
                    "valor_unitario": None if pd.isna(r.get("Valor Unitário (R$/m²)")) else float(r.get("Valor Unitário (R$/m²)")),
                    "nota_anterior": None if pd.isna(s_c.loc[lid]) else float(s_c.loc[lid]),
                })

            prompt_c = f"""
Você é um Engenheiro de Avaliações (ABNT NBR 14.653-2 / CAIXA / Ross-Heidecke).
Estime ou recalibre o **Estado de Conservação** dos imóveis abaixo estritamente na **Escala Oficial CAIXA de 1 a 6**:
- `1` = Demolição
- `2` = Ruim
- `3` = Reparos Importantes
- `4` = Reparos Simples (Regular)
- `5` = Bom
- `6` = Novo / Reformado (USO RESTRITO: só atribua 6 se o imóvel for realmente novo ou totalmente reformado; se `idade_aparente >= 3` sem evidência de reforma total, use no máximo 5).

Mediana geral do Valor Unitário desta base: R$ {vu_med_base:,.2f}/m².
Se `nota_anterior` já estiver coerente com a escala 1–6 (4, 5 ou 6 coerente com padrão/idade/VU), preserve ou ajuste finamente. Evite criar níveis extremos isolados (como apenas 1 imóvel com nota 1 ou 6) sem forte evidência.

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "resultados": [
    {{"linha_id": 0, "conservacao": 5, "motivo": "Bom estado compatível com padrão e R$/m²"}}
  ]
}}
```

IMÓVEIS:
{json.dumps(itens_p, ensure_ascii=False, indent=2)}
"""
            try:
                resp, _, _, _ = _chamar_gemini_inteligente(
                    api_key=api_key,
                    contents=prompt_c,
                    tipo_tarefa="rapido",
                    usar_web=True,
                    temperature=0.1,
                )
                d_c = _extrair_json_bloco(getattr(resp, "text", "") or "")
                for it in (d_c.get("resultados") or []):
                    lid = it.get("linha_id")
                    val_c = _parse_float_seguro(it.get("conservacao"))
                    if lid is not None and lid in df.index and val_c is not None:
                        c_int = max(1, min(6, int(round(val_c))))
                        # Trava de idade >= 3 anos não recebe 6 (Novo) sem reforma
                        id_r = _parse_float_seguro(df.at[lid, "Idade Aparente"]) if "Idade Aparente" in df.columns else None
                        if id_r is not None and id_r >= 3 and c_int >= 6:
                            c_int = 5
                        df.at[lid, "Estado de Conservação"] = float(c_int)
                        n_ia += 1
                        if "Rastreio_Detetive" in df.columns:
                            mot = str(it.get("motivo") or "Estimado via IA (1–6 CAIXA)").strip()[:60]
                            df.at[lid, "Rastreio_Detetive"] = _append_rastreio(
                                df.at[lid, "Rastreio_Detetive"], f"Conservação IA={c_int} ({mot})"
                            )
            except Exception:
                pass

    # Fallback determinístico local para qualquer célula ainda vazia ou fora de 1..6
    s_c2 = _normalizar_num_ptbr(df["Estado de Conservação"])
    vu_all = _normalizar_num_ptbr(df["Valor Unitário (R$/m²)"]) if "Valor Unitário (R$/m²)" in df.columns else pd.Series(np.nan, index=df.index)
    pad_all = _normalizar_num_ptbr(df["Padrão de Acabamento"]) if "Padrão de Acabamento" in df.columns else pd.Series(np.nan, index=df.index)
    n_local = 0
    for idx in df.index:
        v_cur = s_c2.loc[idx]
        if pd.notna(v_cur) and 1 <= float(v_cur) <= 6:
            continue
        id_r = _parse_float_seguro(df.at[idx, "Idade Aparente"]) if "Idade Aparente" in df.columns else None
        est_c = None
        mot_l = ""
        if id_r is not None:
            if id_r <= 1:
                est_c = 6
            elif id_r <= 10:
                est_c = 5
            elif id_r <= 25:
                est_c = 4
            else:
                est_c = 3
            mot_l = f"Idade aparente ({int(round(id_r))}a)"
        else:
            # Estima pelo quantil do Valor Unitário dentro do mesmo Padrão (ou base inteira)
            p_v = pad_all.loc[idx]
            vu_v = vu_all.loc[idx]
            if pd.notna(vu_v):
                sub_vu = vu_all[pad_all == p_v].dropna() if pd.notna(p_v) else vu_all.dropna()
                if len(sub_vu) < 4:
                    sub_vu = vu_all.dropna()
                if len(sub_vu) >= 3:
                    q25, q75 = float(sub_vu.quantile(0.25)), float(sub_vu.quantile(0.75))
                    if vu_v < q25:
                        est_c = 4
                    elif vu_v <= q75:
                        est_c = 5
                    else:
                        est_c = 5
                    mot_l = "Posição relativa R$/m²"
        if est_c is None:
            est_c = 5
            mot_l = "Padrão mercado (Bom)"
        df.at[idx, "Estado de Conservação"] = float(est_c)
        n_local += 1
        if "Rastreio_Detetive" in df.columns:
            df.at[idx, "Rastreio_Detetive"] = _append_rastreio(
                df.at[idx, "Rastreio_Detetive"], f"Conservação estimada={est_c} ({mot_l})"
            )

    # Passo 3: Tratar níveis isolados (violação de micronumerosidade NBR A.2.1 — ex.: 1 único dado com nota 6)
    n_iso_tratados = 0
    if tratar_niveis_isolados in ("reagrupar", "desabilitar"):
        s_cf = _normalizar_num_ptbr(df["Estado de Conservação"])
        # Considera apenas linhas habilitadas ao medir micronumerosidade
        mask_hab = _parse_bool_habilitado(df["Habilitado"]) if "Habilitado" in df.columns else pd.Series(True, index=df.index)
        df_h = df[mask_hab & s_cf.notna()]
        min_nbr_c = minimo_micronumerosidade_nivel_nbr(len(df_h))
        vc = s_cf.loc[df_h.index].round().astype(int).value_counts()

        if tratar_niveis_isolados == "reagrupar" and len(vc) >= 2:
            # Reagrupa níveis abaixo do mínimo para o nível vizinho existente mais próximo (preferindo um nível já válido)
            for _ in range(4):
                s_cf = _normalizar_num_ptbr(df["Estado de Conservação"])
                df_h = df[mask_hab & s_cf.notna()]
                min_nbr_c = minimo_micronumerosidade_nivel_nbr(len(df_h))
                vc = s_cf.loc[df_h.index].round().astype(int).value_counts()
                niveis_baixos = [int(nv) for nv, q in vc.items() if int(q) < min_nbr_c]
                if not niveis_baixos or len(vc) <= 2:
                    break
                # Pega o nível com menos dados primeiro (ex.: 1 único dado 6)
                nv_alvo = min(niveis_baixos, key=lambda x: int(vc[x]))
                outros_nvs = [int(x) for x in vc.index if int(x) != nv_alvo]
                if not outros_nvs:
                    break
                # Escolhe vizinho mais próximo (desempate pelo de maior frequência)
                nv_dest = min(outros_nvs, key=lambda x: (abs(x - nv_alvo), -int(vc[x])))
                idxs_mv = df.index[mask_hab & (s_cf.round() == nv_alvo)].tolist()
                for id_m in idxs_mv:
                    df.at[id_m, "Estado de Conservação"] = float(nv_dest)
                    n_iso_tratados += 1
                    if "Rastreio_Detetive" in df.columns:
                        df.at[id_m, "Rastreio_Detetive"] = _append_rastreio(
                            df.at[id_m, "Rastreio_Detetive"],
                            f"Conservação reagrupada p/ micronumerosidade NBR ({nv_alvo}→{nv_dest})",
                        )
        elif tratar_niveis_isolados == "desabilitar":
            if "Habilitado" not in df.columns:
                df["Habilitado"] = True
            for nv, q in vc.items():
                if int(q) < min_nbr_c:
                    idxs_des = df.index[mask_hab & (s_cf.round() == int(nv))].tolist()
                    for id_d in idxs_des:
                        df.at[id_d, "Habilitado"] = False
                        n_iso_tratados += 1
                        if "Rastreio_Detetive" in df.columns:
                            df.at[id_d, "Rastreio_Detetive"] = _append_rastreio(
                                df.at[id_d, "Rastreio_Detetive"],
                                f"Desabilitado (*) p/ micronumerosidade NBR (Conservação={int(nv)}, n={int(q)}<{min_nbr_c})",
                            )

    partes_m = []
    if n_conv > 0:
        partes_m.append(f"**{n_conv}** convertido(s) de 1–4 → 1–6 CAIXA")
    if n_ia > 0:
        partes_m.append(f"**{n_ia}** estimado(s)/calibrado(s) pela IA")
    if n_local > 0:
        partes_m.append(f"**{n_local}** estimado(s) por idade/mercado local")
    if n_iso_tratados > 0:
        acao_i = "reagrupado(s) p/ nível vizinho" if tratar_niveis_isolados == "reagrupar" else "desabilitado(s) (`*`)"
        partes_m.append(f"**{n_iso_tratados}** dado(s) de nível isolado {acao_i} (micronumerosidade NBR)")

    msg_final = "Estado de Conservação ajustado: " + (" · ".join(partes_m) if partes_m else "nenhuma alteração necessária.") + "."
    return df, {
        "convertidos": n_conv,
        "estimados_ia": n_ia,
        "estimados_local": n_local,
        "isolados_tratados": n_iso_tratados,
        "msg": msg_final,
    }


def _tipo_variavel_sisren_dea(nome_var):
    """Classifica a variável para orientar o cadastro no SisReN / SisDEA."""
    up = str(nome_var or "").upper()
    if any(k in up for k in ("ELEVADOR", "OFERTA", "TRANSA", "PISCINA", "GOURMET", "ESQUINA", "SITUA")):
        return "Dicotômica (0/1)"
    if any(k in up for k in ("PADR", "CONSERV", "SETOR", "LOCALIZA", "VOCA", "INFRA", "VARANDA", "LAZER", "TOPOGRAF", "SOLAR", "VISTA")):
        return "Código Alocado"
    return "Quantitativa"


def _extrair_indices_usados_modelo(df_trab, res, col_y):
    """Retorna os índices exatos de df_trab usados na regressão vencedora."""
    venc = res["vencedor"]
    vars_ativas = res["vars_ativas"]
    y_raw = venc.get("y_raw")
    n_reg = len(y_raw) if y_raw is not None else 0

    if hasattr(y_raw, "index") and len(y_raw.index) == n_reg:
        if set(y_raw.index.tolist()).issubset(set(df_trab.index.tolist())):
            return list(y_raw.index)
    try:
        rl = list(venc["model"].model.data.row_labels)
        if len(rl) == n_reg and set(rl).issubset(set(df_trab.index.tolist())):
            return rl
    except Exception:
        pass
    cols_req = [v for v in vars_ativas if v in df_trab.columns] + ([col_y] if col_y in df_trab.columns else [])
    df_tmp = df_trab.copy()
    for c in cols_req:
        df_tmp[c] = _normalizar_num_ptbr(df_tmp[c])
    return list(df_tmp.dropna(subset=cols_req).index)[:n_reg]


def _aplicar_transf_sisren(arr, transf):
    """Aplica transformação matemática padrão SisReN (x, ln(x), 1/x, x², sqrt(x))."""
    a = np.asarray(arr, dtype=float)
    t = str(transf or "x").strip().lower()
    if t in ("ln(x)", "ln(y)", "ln"):
        if np.any(a <= 0):
            return None
        return np.log(a)
    if t in ("1/x", "1/y"):
        if np.any(np.abs(a) < 1e-12):
            return None
        return 1.0 / a
    if t in ("x²", "y²", "x^2", "y^2"):
        return a ** 2
    if t in ("sqrt(x)", "sqrt(y)", "√x", "√y"):
        if np.any(a < 0):
            return None
        return np.sqrt(a)
    return a


def _inv_transf_y_sisren(yhat, transf_y):
    """Inverte a transformação da variável dependente Y para retornar à escala original (R$/m²)."""
    y = np.asarray(yhat, dtype=float)
    t = str(transf_y or "y").strip().lower()
    if t in ("ln(y)", "ln(x)", "ln"):
        return np.exp(np.clip(y, -50.0, 50.0))
    if t in ("1/y", "1/x"):
        return 1.0 / np.where(np.abs(y) < 1e-12, np.nan, y)
    if t in ("y²", "x²", "y^2", "x^2"):
        return np.sqrt(np.maximum(y, 0.0))
    if t in ("sqrt(y)", "sqrt(x)"):
        return np.maximum(y, 0.0) ** 2
    return y


def _escolher_melhor_transf_sisren(
    df_clean,
    vars_x,
    col_y,
    sig_limite=9.9,
    avaliando=None,
    vu_ref_mercado=None,
    modo_busca_valor=False,
):
    """
    Busca de transformações fiel ao SisReN (x, ln(x), 1/x, x² para X; ln(y), y, 1/y para Y)
    em álgebra matricial vetorizada, priorizando:
      1) Estabilidade da projeção (evita explosões matemáticas como 1/y e oscilações > 50%);
      2) Enquadramento rigoroso na NBR 14.653-2 (TODAS as variáveis <= 9,9% Grau III > Meta > <= 29,9%);
      3) Melhor ajuste (R² / R² original) equilibrado com aderência ao Valor-Alvo / Mercado quando informado.
    """
    from scipy import stats as sp_stats

    y_raw = df_clean[col_y].values.astype(float)
    n = len(y_raw)
    k = len(vars_x)
    dof = n - k - 1
    if dof <= 1:
        return None

    y_min_obs = float(np.min(y_raw))
    y_max_obs = float(np.max(y_raw))
    ref_vu = float(vu_ref_mercado) if (vu_ref_mercado and vu_ref_mercado > 0) else float(np.median(y_raw))
    tem_ref_ext = bool(vu_ref_mercado and vu_ref_mercado > 0)

    ty_opts = []
    for ty in ("ln(y)", "y", "1/y"):
        yv = _aplicar_transf_sisren(y_raw, ty)
        if yv is not None and np.all(np.isfinite(yv)) and np.std(yv) > 1e-10:
            ty_opts.append((ty, yv))
    if not ty_opts:
        return None

    tx_opts = {}
    tem_av = bool(avaliando)
    for v in vars_x:
        xv = df_clean[v].values.astype(float)
        av_v = float(avaliando.get(v, float(np.median(xv)))) if tem_av else float(np.median(xv))
        opts = []
        for tx in ("ln(x)", "x", "1/x", "x²"):
            tv = _aplicar_transf_sisren(xv, tx)
            av_t = _aplicar_transf_sisren([av_v], tx)
            if (
                tv is not None and np.all(np.isfinite(tv)) and np.std(tv) > 1e-10
                and av_t is not None and np.isfinite(av_t[0])
            ):
                opts.append((tx, tv, float(av_t[0])))
        if not opts:
            return None
        tx_opts[v] = opts

    total_grid = len(ty_opts)
    for v in vars_x:
        total_grid *= len(tx_opts[v])

    ones = np.ones(n)
    best = None

    def _eval_fast(ty, yv, combo):
        tx_names = [c[0] for c in combo]
        cols_arr = [c[1] for c in combo]
        av_t_vec = np.array([1.0] + [c[2] for c in combo], dtype=float)
        Xmat = np.column_stack([ones] + cols_arr)
        try:
            xtx = Xmat.T @ Xmat
            xtx_inv = np.linalg.inv(xtx)
            beta = xtx_inv @ (Xmat.T @ yv)
            yhat = Xmat @ beta
            resid = yv - yhat
            sse = float(np.dot(resid, resid))
            ym = yv - yv.mean()
            sst = float(np.dot(ym, ym))
            if sst <= 1e-12 or sse <= 1e-12:
                return None
            r2 = 1.0 - sse / sst
            s2 = sse / dof
            cov_diag = np.diag(xtx_inv)
            if np.any(cov_diag <= 0):
                return None
            se = np.sqrt(s2 * cov_diag)
            tvals = beta[1:] / se[1:]
            pvals_pct = 2.0 * (1.0 - sp_stats.t.cdf(np.abs(tvals), df=dof)) * 100.0
            max_sig = float(np.max(pvals_pct))

            # Checa estabilidade da projeção no avaliando (evita explosões de 1/y ou oscilações > 50%)
            y_av_hat = float(np.dot(av_t_vec, beta))
            if ty == "1/y" and y_av_hat <= 1e-7:
                return None
            vu_av = float(_inv_transf_y_sisren(y_av_hat, ty))
            if not np.isfinite(vu_av) or vu_av <= 0:
                return None

            desv_ref = abs(vu_av - ref_vu) / ref_vu if ref_vu > 0 else 0.0
            lim_estab = 0.40 if (modo_busca_valor and tem_ref_ext) else 0.48
            proj_estavel = 1
            if vu_av < y_min_obs * 0.45 or vu_av > y_max_obs * 1.85:
                proj_estavel = 0
            elif ref_vu > 0 and desv_ref > lim_estab:
                proj_estavel = 0

            # R² na escala original (permite comparar justamente ln(y) vs y vs 1/y)
            y_pred_orig = _inv_transf_y_sisren(yhat, ty)
            if not np.all(np.isfinite(y_pred_orig)):
                return None
            ss_res_o = float(np.sum((y_raw - y_pred_orig) ** 2))
            ss_tot_o = float(np.sum((y_raw - np.mean(y_raw)) ** 2))
            r2_orig = max(0.0, 1.0 - ss_res_o / ss_tot_o) if ss_tot_o > 1e-12 else 0.0

            # Bônus leve de estabilidade para ln(y) e y sobre 1/y
            bonus_ty = 0.008 if ty == "ln(y)" else (0.004 if ty == "y" else 0.0)
            r2_comb = 0.65 * r2 + 0.35 * r2_orig + bonus_ty

            # Ancoragem suave ao valor de mercado / alvo (evita oscilações bruscas ao trocar variáveis)
            if tem_ref_ext and modo_busca_valor:
                metric_comb = r2_comb - 0.38 * min(desv_ref, 0.85)
            elif tem_ref_ext:
                metric_comb = r2_comb - 0.14 * max(0.0, min(desv_ref, 0.85) - 0.08)
            else:
                metric_comb = r2_comb

            rank_key = (
                proj_estavel,
                1 if max_sig <= 9.9 else 0,
                1 if max_sig <= sig_limite else 0,
                1 if max_sig <= 29.9 else 0,
                round(metric_comb, 5) if max_sig <= 29.9 else round(metric_comb - (max_sig - 29.9) * 0.005, 5),
                -max_sig,
            )
            return (rank_key, ty, dict(zip(vars_x, tx_names)), r2, max_sig)
        except Exception:
            return None

    if total_grid <= 800:
        lists_x = [tx_opts[v] for v in vars_x]
        for ty, yv in ty_opts:
            for combo in itertools.product(*lists_x):
                ev = _eval_fast(ty, yv, combo)
                if ev is not None and (best is None or ev[0] > best[0]):
                    best = ev
    else:
        for ty, yv in ty_opts:
            for start_idx in (0, 1):
                cur = [tx_opts[v][min(start_idx, len(tx_opts[v]) - 1)] for v in vars_x]
                for _ in range(3):
                    changed = False
                    for idx_v, v in enumerate(vars_x):
                        best_local = None
                        for cand_opt in tx_opts[v]:
                            trial = list(cur)
                            trial[idx_v] = cand_opt
                            ev = _eval_fast(ty, yv, trial)
                            if ev is not None and (best_local is None or ev[0] > best_local[0][0]):
                                best_local = (ev, cand_opt)
                        if best_local is not None and best_local[1][0] != cur[idx_v][0]:
                            cur[idx_v] = best_local[1]
                            changed = True
                        if best_local is not None and (best is None or best_local[0][0] > best[0]):
                            best = best_local[0]
                    if not changed:
                        break
    return best


def _construir_resultado_sisren(
    df_base,
    vars_x,
    col_y,
    avaliando=None,
    modo="SisReN",
    transf_forcada=None,
    sig_limite=9.9,
    vu_ref_mercado=None,
    modo_busca_valor=False,
):
    """
    Ajusta o modelo estatístico completo com statsmodels seguindo exatamente o SisReN
    (x, ln(x), 1/x, x² em X; ln(y), y, 1/y em Y) e devolve o dicionário padronizado
    100% compatível com a Etapa 5, gráficos, Kit de Replicação e exportação Excel.
    """
    import statsmodels.api as sm
    from scipy import stats as sp_stats
    try:
        from statsmodels.stats.outliers_influence import variance_inflation_factor
    except Exception:
        variance_inflation_factor = None
    try:
        from statsmodels.stats.diagnostic import het_breuschpagan
    except Exception:
        het_breuschpagan = None
    try:
        from statsmodels.stats.stattools import durbin_watson
    except Exception:
        durbin_watson = None

    k = len(vars_x)
    n_min_g1 = 3 * (k + 1)
    n_min_g2 = 4 * (k + 1)
    n_min_g3 = 6 * (k + 1)

    df_num = df_base.copy()
    for c in vars_x + [col_y]:
        if c not in df_num.columns:
            return {"sucesso": False, "erro": f"Coluna ausente: {c}"}
        df_num[c] = _normalizar_num_ptbr(df_num[c])

    var_gargalo = ""
    n_nulos_max = 0
    for c in vars_x:
        nn = int(df_num[c].isna().sum())
        if nn > n_nulos_max:
            n_nulos_max = nn
            var_gargalo = c

    df_clean = df_num.dropna(subset=vars_x + [col_y]).copy()
    n_val = len(df_clean)
    micro_niveis = verificar_micronumerosidade_niveis(df_clean, vars_x)
    micro = {
        "n_valido": n_val,
        "k": k,
        "n_min_g1": n_min_g1,
        "n_min_g2": n_min_g2,
        "n_min_g3": n_min_g3,
        "var_gargalo": var_gargalo if n_nulos_max > 0 else "",
        "niveis": micro_niveis,
    }
    if n_val < n_min_g1:
        return {"sucesso": False, "erro": "MICRONUMEROSIDADE", "micro": micro}

    if transf_forcada is not None:
        ty, tx_map = transf_forcada
    else:
        best_t = _escolher_melhor_transf_sisren(
            df_clean,
            vars_x,
            col_y,
            sig_limite=sig_limite,
            avaliando=avaliando,
            vu_ref_mercado=vu_ref_mercado,
            modo_busca_valor=modo_busca_valor,
        )
        if best_t is None:
            return {"sucesso": False, "erro": "TRANSFORMACAO_INVALIDA", "micro": micro}
        _, ty, tx_map, _, _ = best_t

    y_raw = df_clean[col_y].astype(float)
    y_t_arr = _aplicar_transf_sisren(y_raw.values, ty)
    if y_t_arr is None or not np.all(np.isfinite(y_t_arr)):
        return {"sucesso": False, "erro": "Y_INVALIDO", "micro": micro}
    y_t = pd.Series(y_t_arr, index=df_clean.index, name=col_y)

    X_dict = {}
    for v in vars_x:
        xv_t = _aplicar_transf_sisren(df_clean[v].values, tx_map[v])
        if xv_t is None or not np.all(np.isfinite(xv_t)):
            return {"sucesso": False, "erro": f"X_INVALIDO_{v}", "micro": micro}
        X_dict[v] = xv_t
    X_df = pd.DataFrame(X_dict, index=df_clean.index)
    X_const = sm.add_constant(X_df, has_constant="add")

    model = sm.OLS(y_t, X_const).fit()
    y_pred_orig = _inv_transf_y_sisren(model.fittedvalues.values, ty)
    y_raw_vals = y_raw.values.astype(float)

    ss_res_orig = float(np.sum((y_raw_vals - y_pred_orig) ** 2))
    ss_tot_orig = float(np.sum((y_raw_vals - np.mean(y_raw_vals)) ** 2))
    r2_orig = max(0.0, 1.0 - ss_res_orig / ss_tot_orig) if ss_tot_orig > 1e-12 else 0.0

    p_params = k + 2
    aicc = float(model.aic) + (2.0 * p_params * (p_params + 1.0)) / max(1.0, (n_val - p_params - 1.0))

    pvals_pct = {v: round(float(model.pvalues[v]) * 100.0, 2) for v in vars_x}
    max_sig_pct = max(pvals_pct.values()) if pvals_pct else 100.0

    vifs = {}
    if k >= 2 and variance_inflation_factor is not None:
        X_mat_v = X_const.values
        for i_v, v in enumerate(vars_x, start=1):
            try:
                vifs[v] = round(float(variance_inflation_factor(X_mat_v, i_v)), 2)
            except Exception:
                vifs[v] = 1.0
    else:
        for v in vars_x:
            vifs[v] = 1.0
    max_vif = max(vifs.values()) if vifs else 1.0

    infl = model.get_influence()
    resid_stud = np.asarray(infl.resid_studentized_internal, dtype=float)
    try:
        shapiro_p = round(float(sp_stats.shapiro(model.resid)[1]), 4) if 3 <= n_val <= 5000 else None
    except Exception:
        shapiro_p = None
    try:
        bp_p = round(float(het_breuschpagan(model.resid, X_const)[1]), 4) if het_breuschpagan is not None else None
    except Exception:
        bp_p = None
    try:
        dw_val = round(float(durbin_watson(model.resid)), 2) if durbin_watson is not None else 2.0
    except Exception:
        dw_val = 2.0

    g_reg = "Grau III" if max_sig_pct <= 9.9 else ("Grau II" if max_sig_pct <= 20.0 else ("Grau I" if max_sig_pct <= 29.9 else "Fora NBR"))
    g_dados = "Grau III" if n_val >= n_min_g3 else ("Grau II" if n_val >= n_min_g2 else "Grau I")

    av_pred = None
    if avaliando:
        try:
            x_av_vals = [1.0]
            extrap = []
            for v in vars_x:
                vv = float(avaliando.get(v, float(df_clean[v].median())))
                vmin = float(df_clean[v].min())
                vmax = float(df_clean[v].max())
                if vv < vmin:
                    extrap.append(f"{v} ({vv:g} < mín {vmin:g})")
                elif vv > vmax:
                    extrap.append(f"{v} ({vv:g} > máx {vmax:g})")
                vt_av = _aplicar_transf_sisren([vv], tx_map[v])
                if vt_av is None or not np.isfinite(vt_av[0]):
                    raise ValueError(f"Valor inválido do avaliando em {v}")
                x_av_vals.append(float(vt_av[0]))

            sf = model.get_prediction(np.array([x_av_vals])).summary_frame(alpha=0.20)
            vu_med = float(_inv_transf_y_sisren(sf["mean"].iloc[0], ty))
            vu_lo = float(_inv_transf_y_sisren(sf["mean_ci_lower"].iloc[0], ty))
            vu_hi = float(_inv_transf_y_sisren(sf["mean_ci_upper"].iloc[0], ty))
            if vu_lo > vu_hi:
                vu_lo, vu_hi = vu_hi, vu_lo
            amp_ic80 = ((vu_hi - vu_lo) / vu_med) * 100.0 if vu_med > 0 else 99.0
            g_prec = "Grau III" if amp_ic80 <= 30.0 else ("Grau II" if amp_ic80 <= 40.0 else ("Grau I" if amp_ic80 <= 50.0 else "Fora NBR"))
            area_p = float(avaliando.get("AREA_PRINCIPAL") or 0.0)
            v_tot = vu_med * area_p if area_p > 0 else 0.0
            av_pred = {
                "vu_mediana": round(vu_med, 2),
                "vu_min_ic80": round(vu_lo, 2),
                "vu_max_ic80": round(vu_hi, 2),
                "valor_total_mediana": round(v_tot, 2),
                "amplitude_ic80_pct": round(amp_ic80, 2),
                "grau_precisao": g_prec,
                "arbitrio_inf": round((v_tot if v_tot > 0 else vu_med) * 0.85, 2),
                "arbitrio_sup": round((v_tot if v_tot > 0 else vu_med) * 1.15, 2),
                "extrapolacoes": extrap,
            }
        except Exception:
            av_pred = None

    defesa = (
        f"Modelo de Regressão Linear Múltipla ({modo} / ABNT NBR 14.653-2) ajustado por Mínimos Quadrados Ordinários "
        f"com n = {n_val} dados efetivos e k = {k} variáveis independentes ({', '.join(vars_x)}). "
        f"Transformação da dependente: {ty}; R² = {float(model.rsquared):.4f} (R² ajustado = {float(model.rsquared_adj):.4f}, "
        f"F = {float(model.fvalue):.2f}, p = {float(model.f_pvalue)*100:.2f}%). "
        f"Significância máxima dos regressores: {max_sig_pct:.2f}% ({g_reg} — Tabela 1, item 6); "
        f"Amostragem: {g_dados} (Tabela 1, item 3); FIV máximo = {max_vif:.2f}."
        + (
            f" Intervalo de confiança de 80% com amplitude de {av_pred['amplitude_ic80_pct']:.2f}% ({av_pred['grau_precisao']} — Tabela 2)."
            if av_pred
            else ""
        )
    )

    return {
        "sucesso": True,
        "vars_ativas": list(vars_x),
        "micro": micro,
        "vencedor": {
            "model": model,
            "r2": float(model.rsquared),
            "r2_adj": float(model.rsquared_adj),
            "r2_orig": float(r2_orig),
            "aicc": float(aicc),
            "transf_x": dict(tx_map),
            "transf_y": ty,
            "pvals_pct": pvals_pct,
            "max_sig_pct": float(max_sig_pct),
            "vifs": vifs,
            "y_raw": y_raw,
            "y_pred_orig": y_pred_orig,
        },
        "diagnosticos": {
            "max_vif": float(max_vif),
            "g_reg": g_reg,
            "g_dados": g_dados,
            "shapiro_p": shapiro_p,
            "bp_p": bp_p,
            "durbin_watson": dw_val,
            "resid_stud": resid_stud,
            "moran": None,
            "micro_niveis_ok": bool(micro_niveis["ok"]),
            "micro_niveis": micro_niveis,
        },
        "avaliando_pred": av_pred,
        "defesa_texto": defesa,
        "nota_interacao": "",
    }


def _pontuar_modelo_nbr(res, n_dados_desab=0, sig_limite=9.9, vu_ref_mercado=None, modo_busca_valor=False):
    """
    Calcula pontuação técnica aderente à ABNT NBR 14.653-2 + SisReN + Busca de Valor:
      - Prioridade absoluta para conformidade NBR (TODAS as variáveis <= 9,9% Grau III, FIV < 5, IC 80% <= 30%);
      - Quando `modo_busca_valor=True` e `vu_ref_mercado > 0`, recompensa fortemente o modelo NBR-aprovado
        que mais se aproxima do Valor de Mercado (pesquisa) ou do Valor Estipulado pelo avaliador;
      - Mesmo fora da Busca de Valor, penaliza oscilações exageradas frente à referência regional.
    """
    venc = res["vencedor"]
    diag = res["diagnosticos"]
    av_p = res.get("avaliando_pred") or {}

    sig_max = float(venc.get("max_sig_pct", 100.0))
    fiv_max = float(diag.get("max_vif", 99.0))
    r2_adj = float(venc.get("r2_adj", 0.0))
    r2_orig = float(venc.get("r2_orig", r2_adj))
    ic_amp = float(av_p.get("amplitude_ic80_pct", 99.0)) if av_p else 99.0
    shapiro_p = diag.get("shapiro_p")
    bp_p = diag.get("bp_p")
    n_extrap = len(av_p.get("extrapolacoes") or [])
    n_val = int(res["micro"]["n_valido"])
    k = len(res["vars_ativas"])

    score = 0.0
    # 1. Significância — prioridade máxima para <= 9,9% (Grau III)
    if sig_max <= 9.9:
        score += 65.0
    elif sig_max <= 20.0:
        score += 22.0
    elif sig_max <= 29.9:
        score += 8.0
    else:
        score -= 120.0 + min(50.0, (sig_max - 30.0) * 0.6)

    if sig_max <= sig_limite:
        score += 15.0

    # 2. Precisão — Amplitude IC 80%
    if ic_amp <= 30.0:
        score += 25.0
    elif ic_amp <= 40.0:
        score += 15.0
    elif ic_amp <= 50.0:
        score += 5.0
    else:
        score -= 15.0

    # 3. Multicolinearidade
    if fiv_max < 5.0:
        score += 15.0
    elif fiv_max < 10.0:
        score += 4.0
    else:
        score -= 45.0

    # 4. Poder explicativo (combina R² ajustado + R² na escala original)
    score += max(0.0, min(1.0, 0.7 * r2_adj + 0.3 * r2_orig)) * 45.0

    # 5. Estabilidade da transformação e aderência ao Valor de Mercado / Valor Estipulado
    if venc.get("transf_y") == "ln(y)":
        score += 3.0
    elif venc.get("transf_y") == "1/y":
        score -= 4.0

    if vu_ref_mercado and vu_ref_mercado > 0 and av_p and av_p.get("vu_mediana"):
        desv_mkt = abs(float(av_p["vu_mediana"]) - float(vu_ref_mercado)) / float(vu_ref_mercado)
        if modo_busca_valor:
            score += max(-85.0, 55.0 - desv_mkt * 220.0)
        else:
            score += max(-55.0, 15.0 - max(0.0, desv_mkt - 0.08) * 110.0)

    # 6. Amostragem e pressupostos
    if n_val >= 6 * (k + 1):
        score += 8.0
    elif n_val >= 4 * (k + 1):
        score += 4.0

    if shapiro_p is not None and shapiro_p > 0.05:
        score += 4.0
    if bp_p is not None and bp_p > 0.05:
        score += 4.0

    # 7. Micronumerosidade por característica/nível (NBR 14.653-2, Anexo A, item A.2.1)
    mn_info = (res.get("micro") or {}).get("niveis") or {}
    if mn_info and not mn_info.get("ok", True):
        score -= 95.0 + 25.0 * len(mn_info.get("violacoes_graves") or [])
    elif mn_info and not mn_info.get("ok_estrito_nbr", True):
        score -= 18.0 * len(mn_info.get("violacoes") or [])

    score += min(k, 5) * 1.5
    score -= n_dados_desab * 0.10
    score -= n_extrap * 3.0

    return round(score, 2)


def _enquadramento_nbr(res, sig_limite=9.9):
    """Retorna (atende_norma_geral, atende_meta_escolhida, motivos_reprovacao)."""
    venc = res["vencedor"]
    diag = res["diagnosticos"]
    sig_max = float(venc.get("max_sig_pct", 100.0))
    fiv_max = float(diag.get("max_vif", 99.0))
    n_val = int(res["micro"]["n_valido"])
    k = len(res["vars_ativas"])
    motivos = []
    if sig_max > 29.9:
        motivos.append(f"Significância máxima ({sig_max:.2f}%) acima do limite normativo de 29,9%")
    if fiv_max >= 10.0:
        motivos.append(f"Multicolinearidade severa (FIV = {fiv_max:.2f} ≥ 10)")
    if n_val < 3 * (k + 1):
        motivos.append(f"Micronumerosidade insuficiente (n={n_val} < {3 * (k + 1)})")
    mn_info = (res.get("micro") or {}).get("niveis") or {}
    if mn_info and not mn_info.get("ok", True):
        motivos.append(f"Micronumerosidade por nível violada (NBR A.2.1): {mn_info.get('resumo_str', '')}")
    atende_norma = len(motivos) == 0
    atende_meta = atende_norma and (sig_max <= sig_limite)
    return atende_norma, atende_meta, motivos


def _eh_variavel_terreno(col_name):
    """Retorna True para variáveis relacionadas a terreno (ex.: Área Terreno, Relação Terreno/Construção)."""
    up = str(col_name or "").upper()
    return ("TERR" in up) or ("LOTE" in up)


def _formatar_mapa_desabilitados(lista_desab):
    """Normaliza lista de tuplas (idx, resid) ou (idx, resid, motivo) para dicionário {idx: (resid, motivo)}."""
    mapa = {}
    for item in (lista_desab or []):
        if len(item) >= 3:
            mapa[item[0]] = (item[1], str(item[2]))
        elif len(item) == 2:
            mapa[item[0]] = (item[1], "Ajuste estatístico / Outlier")
    return mapa


def _podar_dados_para_eficiencia(
    df_inicial,
    comb,
    col_y,
    av_sub,
    modo_sw,
    res_inicial,
    max_desab=14,
    sig_limite=9.9,
    max_testes_por_passo=6,
    vu_ref_mercado=None,
    modo_busca_valor=False,
    max_checkpoints_eval=2,
):
    """
    Motor Bidirecional de Habilitação/Desabilitação de Dados (Backward + Forward) com suporte a Busca de Valor:
      - Testa trajetórias partindo tanto de `ln(y)` (padrão SisReN multiplicativo) quanto da
        transformação inicial (ex.: `y` linear), para nunca ficar preso em `y` linear;
      - Em cada passo, avalia Top 4 |DFBETA| na variável de pior significância + Top 3 |Resíduo| + Top 1 Cook
        para desabilitar o dado que MAIS derruba a significância abaixo de 9,9% e eleva R² ajustado
        (e, quando `modo_busca_valor=True`, aproxima a projeção do Valor de Mercado / Alvo dentro da NBR);
      - Passo Forward (REABILITAÇÃO): nos melhores pontos, testa reabilitar cada dado desabilitado —
        se o dado puder voltar mantendo todas as variáveis <= 9,9% sem degradar R² nem afastar do alvo, reabilita!
    """
    import statsmodels.api as sm

    venc_ini = res_inicial["vencedor"]
    ty_ini = venc_ini.get("transf_y", "ln(y)")
    tx_ini = dict(venc_ini.get("transf_x") or {v: "x" for v in comb})

    df_num = df_inicial.copy()
    for c in comb + [col_y]:
        df_num[c] = _normalizar_num_ptbr(df_num[c])
    df_full_clean = df_num.dropna(subset=comb + [col_y]).copy()

    n_ini = len(df_full_clean)
    k = len(comb)
    n_min_abs = 3 * (k + 1)
    lim_rem = min(int(max_desab), max(1, int(n_ini * 0.35)), max(0, n_ini - n_min_abs))
    if lim_rem <= 0:
        return []

    alvo_ativo = bool(modo_busca_valor and vu_ref_mercado and vu_ref_mercado > 0 and av_sub)

    def _fit_ols_fast(d_cur, ty, tx_map):
        y_a = _aplicar_transf_sisren(d_cur[col_y].values, ty)
        if y_a is None or not np.all(np.isfinite(y_a)):
            return None
        X_d = {}
        for v in comb:
            xa = _aplicar_transf_sisren(d_cur[v].values, tx_map[v])
            if xa is None or not np.all(np.isfinite(xa)) or np.std(xa) <= 1e-10:
                return None
            X_d[v] = xa
        X_f = sm.add_constant(pd.DataFrame(X_d, index=d_cur.index), has_constant="add")
        y_s = pd.Series(y_a, index=d_cur.index)
        return sm.OLS(y_s, X_f).fit()

    def _pred_vu_fast(m_ols, ty, tx_map):
        if not av_sub or m_ols is None:
            return None
        try:
            xv = [1.0]
            for v in comb:
                vv = float(av_sub.get(v, float(df_full_clean[v].median())))
                vt = _aplicar_transf_sisren([vv], tx_map[v])
                if vt is None or not np.isfinite(vt[0]):
                    return None
                xv.append(float(vt[0]))
            yhat = float(np.dot(np.array(xv, dtype=float), m_ols.params.values))
            if ty == "1/y" and yhat <= 1e-7:
                return None
            vu = float(_inv_transf_y_sisren(yhat, ty))
            return vu if (np.isfinite(vu) and vu > 0) else None
        except Exception:
            return None

    # Monta até 2 trajetórias iniciais: (1) transformação inicial, (2) ln(y) multiplicativo se inicial não for ln(y)
    trajetorias = [(ty_ini, tx_ini)]
    if ty_ini != "ln(y)":
        tx_ln = {v: ("ln(x)" if _aplicar_transf_sisren(df_full_clean[v].values, "ln(x)") is not None else "x") for v in comb}
        if _aplicar_transf_sisren(df_full_clean[col_y].values, "ln(y)") is not None:
            trajetorias.append(("ln(y)", tx_ln))

    todos_checkpoints = []

    for ty_start, tx_start in trajetorias:
        df_sub = df_full_clean.copy()
        ty_cur = ty_start
        tx_cur = dict(tx_start)
        removidos = []

        for passo in range(lim_rem):
            if len(df_sub) - 1 < n_min_abs:
                break

            if passo == 6:
                bt = _escolher_melhor_transf_sisren(
                    df_sub,
                    comb,
                    col_y,
                    sig_limite=sig_limite,
                    avaliando=av_sub,
                    vu_ref_mercado=vu_ref_mercado,
                    modo_busca_valor=modo_busca_valor,
                )
                if bt is not None:
                    _, ty_cur, tx_cur, _, _ = bt

            m_cur = _fit_ols_fast(df_sub, ty_cur, tx_cur)
            if m_cur is None:
                break

            pvals = {v: float(m_cur.pvalues[v]) * 100.0 for v in comb}
            var_pior = max(pvals, key=pvals.get)
            max_sig_cur = pvals[var_pior]
            r2a_cur = float(m_cur.rsquared_adj)
            vu_cur = _pred_vu_fast(m_cur, ty_cur, tx_cur) if alvo_ativo else None
            desv_cur = abs(vu_cur - float(vu_ref_mercado)) / float(vu_ref_mercado) if (alvo_ativo and vu_cur) else 9.9

            try:
                infl = m_cur.get_influence()
                rs = np.asarray(infl.resid_studentized_internal, dtype=float)
                cooks = np.asarray(infl.cooks_distance[0], dtype=float)
                dfbetas = np.asarray(infl.dfbetas, dtype=float)
            except Exception:
                break

            if max_sig_cur <= min(9.9, sig_limite) and r2a_cur >= 0.93 and float(np.max(np.abs(rs))) < 1.80:
                if not alvo_ativo or desv_cur <= 0.03:
                    break

            pos_cands = []
            motivos_pos = {}
            exog_names = list(m_cur.model.exog_names)
            if var_pior in exog_names and dfbetas.shape[0] == len(df_sub):
                col_j = exog_names.index(var_pior)
                for p in np.argsort(np.abs(dfbetas[:, col_j]))[::-1][:4]:
                    p = int(p)
                    if p not in pos_cands:
                        pos_cands.append(p)
                        motivos_pos[p] = f"Influência em '{var_pior}'"
            for p in np.argsort(np.abs(rs))[::-1][:3]:
                p = int(p)
                if p not in pos_cands:
                    pos_cands.append(p)
                    motivos_pos[p] = "Outlier / Resíduo elevado"
            for p in np.argsort(cooks)[::-1][:1]:
                p = int(p)
                if p not in pos_cands:
                    pos_cands.append(p)
                    motivos_pos[p] = "Alta influência (Cook)"

            melhor_p = None
            for p in pos_cands[:max_testes_por_passo]:
                idx_drop = df_sub.index[p]
                df_try = df_sub.drop(index=[idx_drop])
                m_try = _fit_ols_fast(df_try, ty_cur, tx_cur)
                if m_try is None:
                    continue
                max_sig_try = max(float(m_try.pvalues[v]) * 100.0 for v in comb)
                r2a_try = float(m_try.rsquared_adj)
                vu_try = _pred_vu_fast(m_try, ty_cur, tx_cur) if alvo_ativo else None
                desv_try = abs(vu_try - float(vu_ref_mercado)) / float(vu_ref_mercado) if (alvo_ativo and vu_try) else 9.9

                if max_sig_cur > sig_limite:
                    ganho_sig = max_sig_cur - max_sig_try
                    key_try = (
                        1 if max_sig_try <= sig_limite else 0,
                        1 if max_sig_try <= 29.9 else 0,
                        round(ganho_sig, 3) if max_sig_try > sig_limite else 0.0,
                        round(r2a_try - (0.35 * min(desv_try, 0.8) if alvo_ativo else 0.0), 5),
                    )
                    aceitavel = (ganho_sig > 0.20) or (r2a_try > r2a_cur + 0.004)
                else:
                    if alvo_ativo:
                        aproximou = (desv_try < desv_cur - 0.008) and (r2a_try >= r2a_cur - 0.015)
                        key_try = (
                            1 if max_sig_try <= sig_limite else 0,
                            1 if max_sig_try <= 29.9 else 0,
                            round(-desv_try * 2.0 + r2a_try, 5),
                            -max_sig_try,
                        )
                        aceitavel = (max_sig_try <= sig_limite) and (
                            aproximou or (r2a_try > r2a_cur + 0.005 and desv_try <= desv_cur + 0.015) or (abs(float(rs[p])) >= 1.90)
                        )
                    else:
                        key_try = (
                            1 if max_sig_try <= sig_limite else 0,
                            1 if max_sig_try <= 29.9 else 0,
                            round(r2a_try, 5),
                            -max_sig_try,
                        )
                        aceitavel = (max_sig_try <= sig_limite) and (
                            (r2a_try > r2a_cur + 0.004) or (abs(float(rs[p])) >= 1.85)
                        )

                if aceitavel and (melhor_p is None or key_try > melhor_p[0]):
                    melhor_p = (key_try, idx_drop, round(float(rs[p]), 2), motivos_pos.get(p, "Ajuste estatístico"), df_try, max_sig_try, r2a_try, desv_try)

            if melhor_p is None:
                break

            _, idx_drop, val_r, mot_d, df_sub, ms_new, r2a_new, desv_new = melhor_p
            removidos.append((idx_drop, val_r, mot_d))
            todos_checkpoints.append((df_sub.copy(), list(removidos), ms_new, r2a_new, ty_cur, dict(tx_cur), desv_new))

    if not todos_checkpoints:
        return []

    selecionados = []
    vistos_keys = set()

    def _add_cp(cp):
        if cp is None:
            return
        ck = (len(cp[0]), tuple(sorted([x[0] for x in cp[1]])))
        if ck not in vistos_keys:
            vistos_keys.add(ck)
            selecionados.append(cp)

    cps_meta = [c for c in todos_checkpoints if c[2] <= sig_limite]
    if cps_meta:
        if alvo_ativo:
            _add_cp(min(cps_meta, key=lambda c: (c[6], -c[3])))
        _add_cp(max(cps_meta, key=lambda c: (len(c[0]), c[3])))
        cps_g3 = [c for c in cps_meta if len(c[0]) >= 6 * (k + 1)]
        if cps_g3:
            _add_cp(max(cps_g3, key=lambda c: c[3]))
        _add_cp(max(cps_meta, key=lambda c: c[3]))
    else:
        cps_norma = [c for c in todos_checkpoints if c[2] <= 29.9]
        if cps_norma:
            if alvo_ativo:
                _add_cp(min(cps_norma, key=lambda c: (c[6], -c[3])))
            _add_cp(max(cps_norma, key=lambda c: (c[3], -c[2])))
        else:
            _add_cp(min(todos_checkpoints, key=lambda c: c[2]))

    # Passo Forward (REABILITAÇÃO): tenta devolver dados desabilitados que não estragam o modelo!
    candidatos_finais = []
    for df_cp, rem_cp, ms_cp, r2a_cp, ty_cp, tx_cp, desv_cp in selecionados[:max_checkpoints_eval]:
        df_opt = df_cp.copy()
        rem_opt = list(rem_cp)
        if len(rem_opt) >= 2 and ms_cp <= sig_limite:
            m_base_fw = _fit_ols_fast(df_opt, ty_cp, tx_cp)
            if m_base_fw is not None:
                r2a_ref = float(m_base_fw.rsquared_adj)
                vu_ref_fw = _pred_vu_fast(m_base_fw, ty_cp, tx_cp) if alvo_ativo else None
                desv_ref_fw = abs(vu_ref_fw - float(vu_ref_mercado)) / float(vu_ref_mercado) if (alvo_ativo and vu_ref_fw) else 9.9
                for item_rm in list(rem_opt):
                    idx_back = item_rm[0]
                    if idx_back in df_full_clean.index and idx_back not in df_opt.index:
                        df_back = pd.concat([df_opt, df_full_clean.loc[[idx_back]]]).sort_index()
                        m_bk = _fit_ols_fast(df_back, ty_cp, tx_cp)
                        if m_bk is not None:
                            ms_bk = max(float(m_bk.pvalues[v]) * 100.0 for v in comb)
                            r2a_bk = float(m_bk.rsquared_adj)
                            ok_alvo_fw = True
                            if alvo_ativo:
                                vu_bk = _pred_vu_fast(m_bk, ty_cp, tx_cp)
                                desv_bk = abs(vu_bk - float(vu_ref_mercado)) / float(vu_ref_mercado) if vu_bk else 9.9
                                ok_alvo_fw = desv_bk <= desv_ref_fw + 0.025
                            if ms_bk <= sig_limite and r2a_bk >= r2a_ref - 0.004 and ok_alvo_fw:
                                df_opt = df_back
                                rem_opt.remove(item_rm)
                                r2a_ref = r2a_bk
                                if alvo_ativo and vu_bk:
                                    desv_ref_fw = desv_bk

        res_cp = _construir_resultado_sisren(
            df_base=df_opt,
            vars_x=comb,
            col_y=col_y,
            avaliando=av_sub,
            modo=modo_sw,
            sig_limite=sig_limite,
            vu_ref_mercado=vu_ref_mercado,
            modo_busca_valor=modo_busca_valor,
        )
        if res_cp and res_cp.get("sucesso"):
            at_norma, at_meta, _ = _enquadramento_nbr(res_cp, sig_limite=sig_limite)
            sc_cp = _pontuar_modelo_nbr(
                res_cp,
                n_dados_desab=len(rem_opt),
                sig_limite=sig_limite,
                vu_ref_mercado=vu_ref_mercado,
                modo_busca_valor=modo_busca_valor,
            )
            candidatos_finais.append({
                "score": sc_cp,
                "vars": list(comb),
                "av_valores": dict(av_sub),
                "res": res_cp,
                "df_trab_usado": df_opt.copy(),
                "outliers_desabilitados": list(rem_opt),
                "atende_norma": at_norma,
                "atende_meta": at_meta,
            })

    return candidatos_finais


def otimizar_modelos_nbr(
    df_trab,
    vars_candidatas,
    col_y,
    dados_ia,
    meta,
    modo_sw="SisReN",
    vars_obrigatorias=None,
    min_vars=2,
    max_vars=5,
    permitir_desabilitar_dados=True,
    max_dados_desab=14,
    sig_limite=9.9,
    exigir_var_terreno=False,
    vu_ref_mercado=None,
    modo_busca_valor=False,
    tolerancia_alvo_pct=15.0,
    callback_progresso=None,
):
    """
    Auto-Simulações + Busca de Valor (ABNT NBR 14.653-2):
      - Testa amplamente combinações válidas das variáveis disponíveis + transformações SisReN
        + habilitação/desabilitação bidirecional de dados (Backward + Forward);
      - Exige conformidade com a ABNT NBR 14.653-2 (Sig. <= 9,9% priorizado, nunca > 29,9%, FIV < 10);
      - Quando `modo_busca_valor=True` e `vu_ref_mercado > 0`, busca o modelo dentro das normas
        mais próximo do Valor de Mercado (da pesquisa) ou do Valor Estipulado pelo avaliador;
      - Se nenhum modelo enquadrado na NBR existir OU se mesmo o melhor ficar fora da tolerância
        frente ao valor-alvo, emite alerta explícito recomendando buscar novos dados na Etapa 3.
    """
    vars_obrig = [v for v in (vars_obrigatorias or []) if v in vars_candidatas]
    vars_terreno_disp = [v for v in vars_candidatas if _eh_variavel_terreno(v)]

    if exigir_var_terreno and not vars_terreno_disp:
        return [], {
            "total_testadas": 0,
            "qtd_aprovados_norma": 0,
            "qtd_aprovados_meta": 0,
            "precisa_mais_dados": True,
            "precisa_mais_dados_alvo": False,
            "motivo_alerta": (
                "Regra para Casas ativa: nenhuma coluna de terreno (`Área Terreno (m²)` ou `Relação Terreno/Construção`) "
                "com dados suficientes foi encontrada na base. Preencha a área de terreno na Etapa 3 (ou rode o Modo Detetive)."
            ),
            "dados_sugeridos_buscar": 5,
            "vu_alvo_usado": vu_ref_mercado,
            "melhor_desvio_alvo_pct": None,
        }

    # Calcula referência local da amostra se não foi passada referência externa
    if vu_ref_mercado is None:
        ref_loc = estimar_referencia_local_amostra(df_trab, meta, {}, col_y)
        vu_ref_mercado = ref_loc["vu_medio"] if ref_loc else None

    y_num = _normalizar_num_ptbr(df_trab[col_y])

    if len(vars_candidatas) > 10:
        scores_v = []
        for v in vars_candidatas:
            s_v = _normalizar_num_ptbr(df_trab[v])
            mask_ok = s_v.notna() & y_num.notna()
            comp_ratio = float(mask_ok.mean())
            try:
                corr_abs = abs(float(s_v[mask_ok].corr(y_num[mask_ok], method="spearman")))
                if np.isnan(corr_abs):
                    corr_abs = 0.0
            except Exception:
                corr_abs = 0.0
            scores_v.append((v, comp_ratio * 0.55 + corr_abs * 0.45))
        scores_v.sort(key=lambda x: x[1], reverse=True)
        pool_vars = list(vars_obrig)
        if exigir_var_terreno:
            for vt in vars_terreno_disp:
                if vt not in pool_vars:
                    pool_vars.append(vt)
        for v, _ in scores_v:
            if v not in pool_vars and len(pool_vars) < 10:
                pool_vars.append(v)
    else:
        pool_vars = list(vars_candidatas)

    opcionais = [v for v in pool_vars if v not in vars_obrig]
    k_min = max(1, min_vars, len(vars_obrig))
    k_max = min(max_vars, len(pool_vars))
    obrig_terreno_cnt = sum(1 for v in vars_obrig if _eh_variavel_terreno(v))

    combos_validas = []
    for k in range(k_min, k_max + 1):
        r_opt = k - len(vars_obrig)
        if r_opt < 0 or r_opt > len(opcionais):
            continue
        for comb_opt in itertools.combinations(opcionais, r_opt):
            comb = list(vars_obrig) + list(comb_opt)
            if exigir_var_terreno:
                n_terr = sum(1 for v in comb if _eh_variavel_terreno(v))
                if n_terr == 0:
                    continue
                if n_terr > 1 and obrig_terreno_cnt <= 1:
                    continue
            n_comp = int(df_trab[comb + [col_y]].dropna().shape[0])
            if n_comp >= 3 * (len(comb) + 1):
                combos_validas.append((comb, n_comp))

    if not combos_validas:
        n_total = len(df_trab)
        n_nec = 3 * (k_min + 1)
        return [], {
            "total_testadas": 0,
            "qtd_aprovados_norma": 0,
            "qtd_aprovados_meta": 0,
            "precisa_mais_dados": True,
            "precisa_mais_dados_alvo": False,
            "motivo_alerta": (
                f"Nenhuma combinação válida de {k_min} a {k_max} variáveis"
                + (" (com variável de terreno obrigatória para Casas)" if exigir_var_terreno else "")
                + f" atingiu a micronumerosidade mínima da NBR 14.653-2 (n ≥ {n_nec}). Base atual tem {n_total} linha(s)."
            ),
            "dados_sugeridos_buscar": max(5, n_nec - n_total + 4),
            "vu_alvo_usado": vu_ref_mercado,
            "melhor_desvio_alvo_pct": None,
        }

    combos_validas.sort(key=lambda x: (x[1], len(x[0])), reverse=True)
    combos_testar = [c for c, _ in combos_validas[:50]]

    av_cache = {"AREA_PRINCIPAL": float(meta.get("area_principal") or 100.0)}
    for v in pool_vars:
        av_cache[v] = sugerir_valor_avaliando_por_coluna(v, df_trab, dados_ia, meta=meta)

    resultados = []
    n_fase2 = min(10, len(combos_testar)) if permitir_desabilitar_dados else 0
    total_etapas = len(combos_testar) + n_fase2
    feito = 0

    for comb in combos_testar:
        av_sub = {"AREA_PRINCIPAL": av_cache["AREA_PRINCIPAL"]}
        for v in comb:
            av_sub[v] = av_cache[v]
        try:
            res_c = _construir_resultado_sisren(
                df_base=df_trab,
                vars_x=comb,
                col_y=col_y,
                avaliando=av_sub,
                modo=modo_sw,
                sig_limite=sig_limite,
                vu_ref_mercado=vu_ref_mercado,
                modo_busca_valor=modo_busca_valor,
            )
            if res_c and res_c.get("sucesso"):
                at_norma, at_meta, _ = _enquadramento_nbr(res_c, sig_limite=sig_limite)
                sc = _pontuar_modelo_nbr(
                    res_c,
                    n_dados_desab=0,
                    sig_limite=sig_limite,
                    vu_ref_mercado=vu_ref_mercado,
                    modo_busca_valor=modo_busca_valor,
                )
                resultados.append({
                    "score": sc,
                    "vars": list(comb),
                    "av_valores": dict(av_sub),
                    "res": res_c,
                    "df_trab_usado": df_trab.copy(),
                    "outliers_desabilitados": [],
                    "atende_norma": at_norma,
                    "atende_meta": at_meta,
                })

                # Se violou micronumerosidade por nível (ex.: 1 único dado com Conservação 6) e pode desabilitar dados,
                # testa automaticamente desabilitar os dados desses níveis isolados!
                mn_c = (res_c.get("micro") or {}).get("niveis") or {}
                idxs_iso_c = list(mn_c.get("indices_isolados") or [])
                if (
                    permitir_desabilitar_dados
                    and not mn_c.get("ok", True)
                    and 0 < len(idxs_iso_c) <= min(max_dados_desab, max(2, int(len(df_trab) * 0.20)))
                ):
                    df_san = df_trab.drop(index=[i for i in idxs_iso_c if i in df_trab.index]).copy()
                    if len(df_san) >= 3 * (len(comb) + 1):
                        res_san = _construir_resultado_sisren(
                            df_base=df_san,
                            vars_x=comb,
                            col_y=col_y,
                            avaliando=av_sub,
                            modo=modo_sw,
                            sig_limite=sig_limite,
                            vu_ref_mercado=vu_ref_mercado,
                            modo_busca_valor=modo_busca_valor,
                        )
                        if res_san and res_san.get("sucesso"):
                            at_n_s, at_m_s, _ = _enquadramento_nbr(res_san, sig_limite=sig_limite)
                            sc_s = _pontuar_modelo_nbr(
                                res_san,
                                n_dados_desab=len(idxs_iso_c),
                                sig_limite=sig_limite,
                                vu_ref_mercado=vu_ref_mercado,
                                modo_busca_valor=modo_busca_valor,
                            )
                            mot_iso = f"Micronumerosidade NBR A.2.1 ({mn_c.get('resumo_str', 'nível isolado')[:70]})"
                            rem_iso = [(idx_i, 0.0, mot_iso) for idx_i in idxs_iso_c]
                            resultados.append({
                                "score": sc_s,
                                "vars": list(comb),
                                "av_valores": dict(av_sub),
                                "res": res_san,
                                "df_trab_usado": df_san,
                                "outliers_desabilitados": rem_iso,
                                "atende_norma": at_n_s,
                                "atende_meta": at_m_s,
                            })
        except Exception:
            pass
        feito += 1
        if callback_progresso:
            callback_progresso(min(0.55, feito / max(1, total_etapas)))

    # FASE 2: Poda bidirecional nas 10 combinações mais promissoras (Score + Proximidade ao Alvo + R²)
    if permitir_desabilitar_dados and max_dados_desab > 0 and resultados:
        resultados.sort(key=lambda x: (x["atende_meta"], x["atende_norma"], x["score"]), reverse=True)
        top_fase1 = list(resultados[:5])

        if vu_ref_mercado and vu_ref_mercado > 0:
            def _desv_item(it):
                ap_i = it["res"].get("avaliando_pred") or {}
                vu_i = float(ap_i.get("vu_mediana") or 0.0)
                return abs(vu_i - float(vu_ref_mercado)) / float(vu_ref_mercado) if vu_i > 0 else 99.0

            por_alvo = sorted(resultados, key=_desv_item)
            for cand_a in por_alvo:
                if len(top_fase1) >= 8:
                    break
                if all(set(cand_a["vars"]) != set(t["vars"]) for t in top_fase1):
                    top_fase1.append(cand_a)

        por_r2 = sorted(resultados, key=lambda x: float(x["res"]["vencedor"].get("r2_adj", 0.0)), reverse=True)
        for cand_r2 in por_r2:
            if len(top_fase1) >= 10:
                break
            if all(set(cand_r2["vars"]) != set(t["vars"]) for t in top_fase1):
                top_fase1.append(cand_r2)

        novos_podados = []
        for item in top_fase1:
            rem_ja = list(item.get("outliers_desabilitados") or [])
            lim_rest = max(0, int(max_dados_desab) - len(rem_ja))
            if lim_rest > 0:
                cands_p = _podar_dados_para_eficiencia(
                    df_inicial=item["df_trab_usado"],
                    comb=item["vars"],
                    col_y=col_y,
                    av_sub=item["av_valores"],
                    modo_sw=modo_sw,
                    res_inicial=item["res"],
                    max_desab=lim_rest,
                    sig_limite=sig_limite,
                    max_testes_por_passo=6,
                    vu_ref_mercado=vu_ref_mercado,
                    modo_busca_valor=modo_busca_valor,
                    max_checkpoints_eval=2,
                )
                for cp_it in cands_p:
                    if rem_ja:
                        cp_it["outliers_desabilitados"] = rem_ja + list(cp_it["outliers_desabilitados"])
                novos_podados.extend(cands_p)
            feito += 1
            if callback_progresso:
                callback_progresso(min(1.0, feito / max(1, total_etapas)))

        resultados.extend(novos_podados)

    # Anexa o desvio percentual vs. valor-alvo em cada resultado
    for r in resultados:
        ap_r = r["res"].get("avaliando_pred") or {}
        vu_r = float(ap_r.get("vu_mediana") or 0.0)
        if vu_ref_mercado and vu_ref_mercado > 0 and vu_r > 0:
            r["desvio_alvo_pct"] = round(((vu_r - float(vu_ref_mercado)) / float(vu_ref_mercado)) * 100.0, 2)
        else:
            r["desvio_alvo_pct"] = None

    aprovados_norma = [r for r in resultados if r["atende_norma"]]
    aprovados_meta = [r for r in aprovados_norma if r["atende_meta"]]

    # Se existirem modelos <= 9,9% (meta), prioriza exclusivamente eles no topo!
    pool_rank = aprovados_meta if aprovados_meta else aprovados_norma
    pool_rank.sort(key=lambda x: (x["atende_meta"], x["score"]), reverse=True)

    top_unicos = []
    vistos_keys = set()
    for r in pool_rank:
        chave_r = (tuple(sorted(r["vars"])), len(r["outliers_desabilitados"]))
        if chave_r not in vistos_keys:
            vistos_keys.add(chave_r)
            top_unicos.append(r)
        if len(top_unicos) >= 5:
            break

    precisa_mais_dados = len(aprovados_norma) == 0
    precisa_mais_dados_alvo = False
    motivo_alerta = ""
    dados_sug = 0
    melhor_desvio_pct = None

    if top_unicos and top_unicos[0].get("desvio_alvo_pct") is not None:
        melhor_desvio_pct = float(top_unicos[0]["desvio_alvo_pct"])

    area_av_d = float(meta.get("area_principal") or 0.0)

    if precisa_mais_dados:
        n_base = len(df_trab)
        melhor_reprov = max(resultados, key=lambda x: x["score"]) if resultados else None
        det_pior = ""
        if melhor_reprov:
            sig_m = float(melhor_reprov["res"]["vencedor"].get("max_sig_pct", 100.0))
            fiv_m = float(melhor_reprov["res"]["diagnosticos"].get("max_vif", 99.0))
            det_pior = f" (melhor tentativa ficou com Sig. Máx. = {sig_m:.2f}% e FIV = {fiv_m:.2f})."
        motivo_alerta = (
            f"Mesmo testando {len(combos_testar)} combinações de variáveis"
            + (" (mantendo variável de terreno obrigatória para Casas)" if exigir_var_terreno else "")
            + f" e habilitando/desabilitando dados influentes, nenhum modelo atendeu à ABNT NBR 14.653-2 (Sig. ≤ 29,9% e FIV < 10){det_pior} "
            "A base atual precisa de **mais dados comparáveis e homogêneos** na região do imóvel avaliando."
        )
        dados_sug = max(8, int(n_base * 0.30))
    elif modo_busca_valor and vu_ref_mercado and vu_ref_mercado > 0 and melhor_desvio_pct is not None and abs(melhor_desvio_pct) > float(tolerancia_alvo_pct):
        precisa_mais_dados_alvo = True
        v_tot_melhor = float((top_unicos[0]["res"].get("avaliando_pred") or {}).get("valor_total_mediana") or 0.0)
        v_tot_alvo = float(vu_ref_mercado) * area_av_d if area_av_d > 0 else 0.0
        direcao = "acima" if melhor_desvio_pct > 0 else "abaixo"
        motivo_alerta = (
            f"**Busca de Valor — Novos Dados Necessários:** dentre os {len(aprovados_norma)} modelo(s) dentro da ABNT NBR 14.653-2, "
            f"o mais próximo do alvo atingiu **{fmt_moeda_ptbr(v_tot_melhor)}** ({melhor_desvio_pct:+.1f}%, {direcao} do alvo de **{fmt_moeda_ptbr(v_tot_alvo)}** — "
            f"fora da tolerância de ±{float(tolerancia_alvo_pct):.0f}%). "
            "Para convergir ao valor de mercado/estipulado **sem forçar o modelo fora das normas**, adicione mais amostras semelhantes nessa faixa de valor na Etapa 3."
        )
        dados_sug = 8
    elif len(aprovados_meta) == 0:
        motivo_alerta = (
            f"Caso especial: nenhuma combinação atingiu todas as significâncias ≤ {sig_limite:.1f}% (Grau III) mesmo testando habilitar/desabilitar dados. "
            f"Exibindo {len(top_unicos)} melhor(es) alternativa(s) em Grau II/I (≤ 29,9%). Para atingir ≤ 9,9%, busque mais amostras semelhantes na Etapa 3."
        )
        dados_sug = 6

    diag_opt = {
        "total_testadas": len(combos_testar),
        "qtd_aprovados_norma": len(aprovados_norma),
        "qtd_aprovados_meta": len(aprovados_meta),
        "precisa_mais_dados": precisa_mais_dados,
        "precisa_mais_dados_alvo": precisa_mais_dados_alvo,
        "motivo_alerta": motivo_alerta,
        "dados_sugeridos_buscar": dados_sug,
        "vu_alvo_usado": round(float(vu_ref_mercado), 2) if (vu_ref_mercado and vu_ref_mercado > 0) else None,
        "melhor_desvio_alvo_pct": melhor_desvio_pct,
    }
    return top_unicos, diag_opt


def montar_auditoria_replicacao(df_base_completa, df_trab, res, col_y):
    """
    Gera a tabela completa de auditoria (HABILITADO vs. DESABILITADO + motivo + estimado + resíduo)
    e a tabela limpa pronta para colagem direta no SisReN / SisDEA.
    """
    venc = res["vencedor"]
    diag = res["diagnosticos"]
    vars_ativas = res["vars_ativas"]

    df_full = df_base_completa.copy() if df_base_completa is not None else df_trab.copy()
    idx_trab_set = set(df_trab.index.tolist())

    # Descobre os índices exatos efetivamente usados na regressão vencedora
    y_raw = venc.get("y_raw")
    n_reg = len(y_raw) if y_raw is not None else 0
    indices_usados = None

    if hasattr(y_raw, "index") and len(y_raw.index) == n_reg:
        if set(y_raw.index.tolist()).issubset(set(df_trab.index.tolist())):
            indices_usados = list(y_raw.index)

    if indices_usados is None:
        try:
            rl = list(venc["model"].model.data.row_labels)
            if len(rl) == n_reg and set(rl).issubset(set(df_trab.index.tolist())):
                indices_usados = rl
        except Exception:
            pass

    if indices_usados is None:
        cols_req = [v for v in vars_ativas if v in df_trab.columns] + ([col_y] if col_y in df_trab.columns else [])
        df_tmp_ok = df_trab.copy()
        for c in cols_req:
            df_tmp_ok[c] = _normalizar_num_ptbr(df_tmp_ok[c])
        indices_usados = list(df_tmp_ok.dropna(subset=cols_req).index)[:n_reg]

    # Mapa índice -> (y_estimado, resid_stud)
    y_pred_arr = np.asarray(venc.get("y_pred_orig", []), dtype=float)
    res_stud_arr = np.asarray(diag.get("resid_stud", []), dtype=float)
    mapa_est = {}
    mapa_res = {}
    for pos, idx_u in enumerate(indices_usados):
        if pos < len(y_pred_arr):
            mapa_est[idx_u] = round(float(y_pred_arr[pos]), 2)
        if pos < len(res_stud_arr):
            mapa_res[idx_u] = round(float(res_stud_arr[pos]), 3)

    usados_set = set(indices_usados)

    # Mapeia colunas de identificação padrão SisReN
    mapa_id = {
        "Endereço": ("ENDERE",),
        "Complemento": ("COMPLEMENTO",),
        "Bairro": ("BAIRRO",),
        "Informante": ("INFORMANTE", "FONTE", "IMOBILI"),
        "Telefone": ("TELEFONE", "FONE", "CONTATO"),
    }

    cols_req_all = [v for v in vars_ativas if v in df_full.columns] + ([col_y] if col_y in df_full.columns else [])

    # Monta DataFrame de Auditoria (todos os dados da base)
    linhas_aud = []
    for n_seq, (idx_row, row) in enumerate(df_full.iterrows(), start=1):
        rec = {"Nº Dado": n_seq}
        if idx_row in usados_set:
            rs_val = mapa_res.get(idx_row)
            rec["Status_SisReN_SisDEA"] = "HABILITADO"
            if rs_val is not None and abs(rs_val) > 2.0:
                rec["Motivo_Status"] = f"Usado no modelo (Atenção: Resíduo {rs_val:+.2f}σ)"
            else:
                rec["Motivo_Status"] = "Usado no modelo"
            rec["Valor Estimado (R$/m²)"] = mapa_est.get(idx_row, np.nan)
            rec["Resíduo Studentizado"] = rs_val if rs_val is not None else np.nan
        else:
            rec["Status_SisReN_SisDEA"] = "DESABILITADO"
            outliers_map = st.session_state.get("outliers_desabilitados_map") or {}
            if idx_row in outliers_map:
                val_om = outliers_map[idx_row]
                if isinstance(val_om, (tuple, list)) and len(val_om) >= 2:
                    rec["Motivo_Status"] = f"Desabilitado — {val_om[1]} (Resíduo {float(val_om[0]):+.2f}σ)"
                else:
                    rec["Motivo_Status"] = f"Desabilitado — Removido na otimização (Resíduo {float(val_om):+.2f}σ)"
            elif "Habilitado" in df_full.columns and not bool(row.get("Habilitado", True)):
                rec["Motivo_Status"] = "Desabilitado — Marcado com '*' (Habilitado = False) na base"
            elif idx_row not in idx_trab_set:
                rec["Motivo_Status"] = "Desabilitado — Fora do filtro de bairro ou desabilitado"
            else:
                falt_cols = []
                for c_r in cols_req_all:
                    v_num = pd.to_numeric(_normalizar_num_ptbr(pd.Series([row.get(c_r)])), errors="coerce").iloc[0]
                    if pd.isna(v_num):
                        falt_cols.append(c_r)
                if falt_cols:
                    rec["Motivo_Status"] = "Desabilitado — Falta dado em: " + ", ".join(falt_cols[:4])
                else:
                    rec["Motivo_Status"] = "Desabilitado — Outlier / Removido pelo motor"
            rec["Valor Estimado (R$/m²)"] = np.nan
            rec["Resíduo Studentizado"] = np.nan

        for col_alvo, chaves in mapa_id.items():
            col_ach = next((c for c in df_full.columns if any(k in c.upper() for k in chaves)), None)
            val_id = row.get(col_ach, "") if col_ach else ""
            rec[col_alvo] = "" if pd.isna(val_id) else str(val_id).strip()

        for v in vars_ativas:
            if v in df_full.columns:
                v_n = pd.to_numeric(_normalizar_num_ptbr(pd.Series([row.get(v)])), errors="coerce").iloc[0]
                rec[v] = np.nan if pd.isna(v_n) else float(v_n)
        if col_y in df_full.columns:
            y_n = pd.to_numeric(_normalizar_num_ptbr(pd.Series([row.get(col_y)])), errors="coerce").iloc[0]
            rec[col_y] = np.nan if pd.isna(y_n) else float(y_n)

        linhas_aud.append(rec)

    df_auditoria = pd.DataFrame(linhas_aud)

    # Aba limpa para colagem direta no SisReN / SisDEA (apenas HABILITADOS, ordem exata)
    cols_colar = ["Endereço", "Complemento", "Bairro", "Informante", "Telefone"] + [
        v for v in vars_ativas if v in df_auditoria.columns
    ] + ([col_y] if col_y in df_auditoria.columns else [])
    df_colar = df_auditoria[df_auditoria["Status_SisReN_SisDEA"] == "HABILITADO"][cols_colar].reset_index(drop=True)

    return df_colar, df_auditoria


def _estilizar_planilha_openpyxl(wb):
    """Aplica estilo profissional e cores de status (HABILITADO verde / DESABILITADO vermelho) no Excel."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_ok = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    font_ok = Font(name="Calibri", size=10, bold=True, color="274E13")
    fill_warn = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    font_warn = Font(name="Calibri", size=10, bold=True, color="7F6000")
    fill_off = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    font_off = Font(name="Calibri", size=10, bold=True, color="9C0006")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    thin = Side(border_style="thin", color="D9E1F2")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions

        # Cabeçalho
        for col_idx in range(1, ws.max_column + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = fill_hdr
            c.font = font_hdr
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell
        ws.row_dimensions[1].height = 26

        # Identifica colunas de status e significância se existirem
        col_status_idx = None
        col_sig_idx = None
        for col_idx in range(1, ws.max_column + 1):
            h_val = str(ws.cell(row=1, column=col_idx).value or "").strip()
            if h_val == "Status_SisReN_SisDEA":
                col_status_idx = col_idx
            elif h_val == "Significância (%)":
                col_sig_idx = col_idx

        # Corpo
        for r_idx in range(2, ws.max_row + 1):
            status_val = str(ws.cell(row=r_idx, column=col_status_idx).value or "").upper() if col_status_idx else ""
            for c_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = border_cell
                cell.alignment = Alignment(vertical="center", wrap_text=(ws.title == "4_Equacao_e_Conferencia"))
                if col_status_idx and status_val == "HABILITADO":
                    if c_idx == col_status_idx:
                        cell.fill = fill_ok
                        cell.font = font_ok
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_status_idx and status_val == "DESABILITADO":
                    cell.fill = fill_off
                    if c_idx == col_status_idx:
                        cell.font = font_off
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                elif r_idx % 2 == 1:
                    cell.fill = fill_zebra

                # Alerta de cores na coluna Significância (%): <=9.9 verde | >9.9 amarelo | >29.9 vermelho
                if col_sig_idx and c_idx == col_sig_idx:
                    try:
                        s_val_num = float(str(cell.value).replace(",", "."))
                        if s_val_num > 29.9:
                            cell.fill = fill_off
                            cell.font = font_off
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        elif s_val_num > 9.9:
                            cell.fill = fill_warn
                            cell.font = font_warn
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        else:
                            cell.fill = fill_ok
                            cell.font = font_ok
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                    except Exception:
                        pass

        # Largura automática controlada
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 10
            for r_idx in range(1, min(ws.max_row + 1, 80)):
                val = ws.cell(row=r_idx, column=col_idx).value
                if val is not None:
                    s_val = str(val).split("\n")[0]
                    if len(s_val) > max_len:
                        max_len = len(s_val)
            ws.column_dimensions[col_letter].width = min(max_len + 4, 52)


def gerar_excel_calculo_laudo(df_origem, res, col_y, meta, av_valores, eq_laudo, modo_sw, df_base_completa=None):
    """
    Cria o Pacote Completo de Replicação SisReN / SisDEA em Excel estilizado:
      1_Colar_SisReN_SisDEA        -> Somente dados HABILITADOS, ordem exata para Ctrl+C / Ctrl+V
      2_Habilitados_e_Desabilitados -> Todos os dados da base indicando HABILITADO / DESABILITADO e o motivo
      3_Variaveis_e_Transformacoes -> Variáveis, tipo, transformação, valor do avaliando, beta, sig, FIV, min/max
      4_Equacao_e_Conferencia      -> Equação pronta, defesa técnica e espelho completo para conferir no programa
    """
    venc = res["vencedor"]
    diag = res["diagnosticos"]
    av_p = res["avaliando_pred"] or {}
    vars_ativas = res["vars_ativas"]

    df_colar, df_auditoria = montar_auditoria_replicacao(
        df_base_completa=df_base_completa if df_base_completa is not None else df_origem,
        df_trab=df_origem,
        res=res,
        col_y=col_y,
    )

    n_hab = int((df_auditoria["Status_SisReN_SisDEA"] == "HABILITADO").sum())
    n_des = int((df_auditoria["Status_SisReN_SisDEA"] == "DESABILITADO").sum())

    # Aba 3: Configuração exata das Variáveis, Transformações e Valores do Avaliando
    linhas_vars = [
        {
            "Papel no Modelo": "Dependente (Y)",
            "Variável": col_y,
            "Tipo Sugerido (SisReN/SisDEA)": "Quantitativa",
            "Transformação no Programa": venc.get("transf_y", "y"),
            "Valor no Avaliando": round(av_p.get("vu_mediana", 0.0), 2) if av_p else "",
            "Coeficiente (β)": round(float(venc["model"].params["const"]), 8),
            "Significância (%)": "Intercepto (β₀)",
            "FIV / VIF": "—",
            "Mínimo Amostra": round(float(df_colar[col_y].min()), 2) if col_y in df_colar.columns and len(df_colar) else "",
            "Máximo Amostra": round(float(df_colar[col_y].max()), 2) if col_y in df_colar.columns and len(df_colar) else "",
        }
    ]
    for v in vars_ativas:
        v_min = round(float(df_colar[v].min()), 2) if v in df_colar.columns and len(df_colar) else ""
        v_max = round(float(df_colar[v].max()), 2) if v in df_colar.columns and len(df_colar) else ""
        linhas_vars.append({
            "Papel no Modelo": "Independente (X)",
            "Variável": v,
            "Tipo Sugerido (SisReN/SisDEA)": _tipo_variavel_sisren_dea(v),
            "Transformação no Programa": venc["transf_x"].get(v, "x"),
            "Valor no Avaliando": av_valores.get(v, ""),
            "Coeficiente (β)": round(float(venc["model"].params[v]), 8),
            "Significância (%)": round(float(venc["pvals_pct"][v]), 2),
            "FIV / VIF": venc["vifs"][v],
            "Mínimo Amostra": v_min,
            "Máximo Amostra": v_max,
        })
    df_vars_cfg = pd.DataFrame(linhas_vars)

    # Aba 4: Roteiro de Replicação, Equação Pronta e Espelho de Conferência
    linhas_resumo = [
        ("ROTEIRO RÁPIDO", f"1) Copie a aba '1_Colar_SisReN_SisDEA' ({n_hab} dados habilitados) e cole no {modo_sw}. 2) Configure as variáveis e transformações conforme a aba '3_Variaveis_e_Transformacoes'. 3) Digite os valores do Avaliando e confira se R², Intercepto e Valor Unitário batem com o espelho abaixo."),
        ("Software Alvo", modo_sw),
        ("Total de Dados na Base", len(df_auditoria)),
        ("Dados HABILITADOS (Usados)", n_hab),
        ("Dados DESABILITADOS (Ver Aba 2)", n_des),
        ("Endereço do Avaliando", meta.get("endereco", "")),
        ("Bairro", meta.get("bairro", "")),
        ("Região (Capital)", meta.get("regiao", "")),
        ("Cidade", meta.get("cidade", "")),
        ("Tipologia", meta.get("tipologia", "")),
        ("Área Principal (m²)", meta.get("area_principal", "")),
        ("Valor Unitário Mediana (R$/m²)", round(av_p.get("vu_mediana", 0.0), 2) if av_p else ""),
        ("Valor Total Mediana (R$)", round(av_p.get("valor_total_mediana", 0.0), 2) if av_p.get("valor_total_mediana") else ""),
        ("Amplitude IC 80% (%)", round(av_p.get("amplitude_ic80_pct", 0.0), 2) if av_p else ""),
        ("Grau de Precisão", av_p.get("grau_precisao", "")),
        ("Campo de Arbítrio Inferior (R$)", round(av_p.get("arbitrio_inf", 0.0), 2) if av_p else ""),
        ("Campo de Arbítrio Superior (R$)", round(av_p.get("arbitrio_sup", 0.0), 2) if av_p else ""),
        ("R² (Modelo)", round(float(venc["r2"]), 4)),
        ("R² Ajustado", round(float(venc["r2_adj"]), 4)),
        ("AICc (Akaike)", round(float(venc["aicc"]), 2)),
        ("Significância Máxima (%)", round(float(venc["max_sig_pct"]), 2)),
        ("FIV Máximo", round(float(diag["max_vif"]), 2)),
        ("Shapiro-Wilk (p)", diag.get("shapiro_p", "")),
        ("Breusch-Pagan (p)", diag.get("bp_p", "")),
        ("Durbin-Watson", diag.get("durbin_watson", "")),
        ("Variável Dependente (Transf.)", f"{col_y}  [{venc.get('transf_y', 'y')}]"),
        ("Intercepto (β₀)", round(float(venc["model"].params["const"]), 8)),
        ("Equação Pronta para Laudo", eq_laudo),
        ("Defesa Técnica", res.get("defesa_texto", "")),
    ]
    df_resumo = pd.DataFrame(linhas_resumo, columns=["Item / Conferência", "Valor / Configuração Exata"])

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_colar.to_excel(writer, sheet_name="1_Colar_SisReN_SisDEA", index=False)
        df_auditoria.to_excel(writer, sheet_name="2_Habilitados_e_Desabilitados", index=False)
        df_vars_cfg.to_excel(writer, sheet_name="3_Variaveis_e_Transformacoes", index=False)
        df_resumo.to_excel(writer, sheet_name="4_Equacao_e_Conferencia", index=False)
        _estilizar_planilha_openpyxl(writer.book)
    return buf.getvalue()


def mesclar_sem_duplicatas(df_existente, df_novos):
    """Concatena novos dados na Planilha-Mãe evitando linhas duplicadas (mesmo Endereço + Valor Unitário)."""
    if df_existente is None or len(df_existente) == 0:
        return df_novos.copy().reset_index(drop=True)
    if df_novos is None or len(df_novos) == 0:
        return df_existente.copy().reset_index(drop=True)

    df_comb = pd.concat([df_existente, df_novos], ignore_index=True)
    col_end = next((c for c in df_comb.columns if "ENDERE" in c.upper()), None)
    col_vu = next((c for c in df_comb.columns if "VALOR UNIT" in c.upper()), None)
    if col_end and col_vu:
        k_end = df_comb[col_end].astype(str).str.strip().str.lower()
        k_vu = _normalizar_num_ptbr(df_comb[col_vu]).round(2).astype(str)
        df_comb["_dedup_key"] = k_end + "||" + k_vu
        # Mantém linhas sem endereço intactas, deduplica apenas quando endereço foi informado
        tem_end = k_end.isin(["", "nan", "none"]) == False
        dup_mask = tem_end & df_comb.duplicated(subset=["_dedup_key"], keep="last")
        df_comb = df_comb[~dup_mask].drop(columns=["_dedup_key"]).reset_index(drop=True)
    return df_comb


def drive_salvar_bytes(service, folder_id, nome_arquivo, arquivo_bytes):
    """Salva ou atualiza um arquivo .xlsx em bytes dentro de uma pasta do Google Drive."""
    buf = io.BytesIO(arquivo_bytes)
    media = MediaIoBaseUpload(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )
    q = f"'{folder_id}' in parents and name='{nome_arquivo}' and trashed=false"
    existentes = service.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])
    if existentes:
        fid = existentes[0]["id"]
        service.files().update(fileId=fid, media_body=media, supportsAllDrives=True).execute()
        return fid, "atualizada"
    meta_f = {"name": nome_arquivo, "parents": [folder_id]}
    criado = service.files().create(body=meta_f, media_body=media, fields="id", supportsAllDrives=True).execute()
    return criado["id"], "criada"


def drive_salvar_planilha(service, folder_id, nome_arquivo, df_para_salvar):
    buf = io.BytesIO()
    df_para_salvar.to_excel(buf, index=False)
    return drive_salvar_bytes(service, folder_id, nome_arquivo, buf.getvalue())


CAPITAIS_BRASIL_NORM = {
    "aracaju", "belem", "belo horizonte", "bh", "boa vista", "brasilia", "bsb",
    "campo grande", "cuiaba", "curitiba", "florianopolis", "fortaleza", "goiania",
    "joao pessoa", "macapa", "maceio", "manaus", "natal", "palmas", "porto alegre",
    "porto velho", "recife", "rio branco", "rio de janeiro", "rj", "salvador",
    "sao luis", "sao paulo", "sp", "teresina", "vitoria",
}


def eh_capital_brasil(cidade):
    """Retorna True se a cidade informada for uma das 27 capitais brasileiras."""
    if not cidade:
        return False
    c_norm = unicodedata.normalize("NFKD", str(cidade)).encode("ascii", "ignore").decode("ascii")
    c_norm = re.sub(r"\s*-\s*[a-z]{2}$", "", c_norm.lower().strip())
    c_norm = re.sub(r"\s+", " ", c_norm).strip()
    return c_norm in CAPITAIS_BRASIL_NORM


def drive_garantir_arvore_cidade(service, cidade, tipologia="Casa", regiao="", bairro=""):
    """
    Garante a árvore de pastas no Google Drive:
    - Cidades comuns: AvaliaPro_Bases / <Cidade> / <Tipologia> (+ subpasta Calculos_Laudos)
    - Capitais:       AvaliaPro_Bases / <Cidade> / <Região> / <Bairro> / <Tipologia> (+ subpasta Calculos_Laudos)
    """
    parent_drive_id = st.secrets.get("DRIVE_FOLDER_ID", None) if hasattr(st, "secrets") else None
    root_id, _ = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)

    nome_cidade = _sanitizar_nome_arquivo(cidade, fallback="Geral").replace("_", " ")
    nome_tip = _sanitizar_nome_arquivo(tipologia, fallback="Geral").replace("_", " ")
    cidade_id, _ = drive_garantir_pasta(service, nome_cidade, parent_id=root_id)

    if eh_capital_brasil(cidade):
        nome_reg = _sanitizar_nome_arquivo(regiao, fallback="Regiao_Geral").replace("_", " ")
        nome_bai = _sanitizar_nome_arquivo(bairro, fallback="Bairro_Geral").replace("_", " ")
        reg_id, _ = drive_garantir_pasta(service, nome_reg, parent_id=cidade_id)
        bai_id, _ = drive_garantir_pasta(service, nome_bai, parent_id=reg_id)
        destino_id, _ = drive_garantir_pasta(service, nome_tip, parent_id=bai_id)
        caminho_rel = f"{nome_cidade}/{nome_reg}/{nome_bai}/{nome_tip}"
    else:
        destino_id, _ = drive_garantir_pasta(service, nome_tip, parent_id=cidade_id)
        caminho_rel = f"{nome_cidade}/{nome_tip}"

    calculos_id, _ = drive_garantir_pasta(service, PASTA_CALCULOS_LAUDOS, parent_id=destino_id)
    return root_id, destino_id, calculos_id, caminho_rel


def drive_alimentar_planilha_mae(service, cidade, tipologia, df_novos, origem_tag="", regiao="", bairro=""):
    """Alimenta automaticamente a Planilha-Mãe na pasta correta (Cidade/Tipologia ou Capital/Região/Bairro/Tipologia)."""
    _, destino_id, _, caminho_rel = drive_garantir_arvore_cidade(
        service, cidade, tipologia=tipologia, regiao=regiao, bairro=bairro
    )
    nome_cidade_limpo = _sanitizar_nome_arquivo(cidade, "Geral")
    if eh_capital_brasil(cidade) and str(bairro or "").strip():
        nome_mae = f"Planilha_Mae_{nome_cidade_limpo}_{_sanitizar_nome_arquivo(bairro, 'Bairro')}_{tipologia}.xlsx"
    else:
        nome_mae = f"Planilha_Mae_{nome_cidade_limpo}_{tipologia}.xlsx"

    q = f"'{destino_id}' in parents and name='{nome_mae}' and trashed=false"
    existentes = service.files().list(q=q, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])

    df_add = padronizar_para_planilha_mae(
        df_novos,
        cidade_default=str(cidade or "Geral"),
        tipologia_default=tipologia,
        origem_default=origem_tag,
    )

    if existentes:
        buf_old = drive_baixar_bytes(service, existentes[0]["id"])
        df_old, _, _ = ler_planilha_mae(buf_old)
        df_final = mesclar_sem_duplicatas(df_old, df_add)
    else:
        df_final = df_add.reset_index(drop=True)

    _, acao = drive_salvar_planilha(service, destino_id, nome_mae, df_final)
    return nome_mae, caminho_rel, len(df_final), acao


def drive_carregar_tabela_setor(service):
    """Carrega Tabela_Setor_Urbano_Bairros.xlsx da pasta AvaliaPro_Bases no Drive (mesclando com a semente oficial)."""
    base_sem = obter_tabela_setor_padrao_df()
    if service is None:
        return base_sem, False
    try:
        parent_drive_id = st.secrets.get("DRIVE_FOLDER_ID", None) if hasattr(st, "secrets") else None
        root_id, _ = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)
        q = f"'{root_id}' in parents and name='{ARQ_TABELA_SETOR_DRIVE}' and trashed=false"
        arqs = service.files().list(q=q, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])
        if arqs:
            buf = drive_baixar_bytes(service, arqs[0]["id"])
            df_drv = importar_excel_setor_urbano(buf)
            return _mesclar_tabelas_setor(base_sem, df_drv), True
    except Exception:
        pass
    return base_sem, False


def drive_salvar_tabela_setor(service, df_tabela):
    """Salva Tabela_Setor_Urbano_Bairros.xlsx na raiz de AvaliaPro_Bases no Google Drive."""
    if service is None or df_tabela is None or len(df_tabela) == 0:
        return False, "Drive desconectado"
    try:
        parent_drive_id = st.secrets.get("DRIVE_FOLDER_ID", None) if hasattr(st, "secrets") else None
        root_id, _ = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)
        _, acao = drive_salvar_planilha(service, root_id, ARQ_TABELA_SETOR_DRIVE, df_tabela)
        return True, f"Tabela `{PASTA_DRIVE_PADRAO}/{ARQ_TABELA_SETOR_DRIVE}` {acao} no Drive ({len(df_tabela)} bairros)."
    except Exception as exc:
        return False, str(exc)


def drive_listar_cidades_bases(service):
    """Lista todas as pastas de cidades existentes dentro de AvaliaPro_Bases no Google Drive."""
    if service is None:
        return []
    try:
        parent_drive_id = st.secrets.get("DRIVE_FOLDER_ID", None) if hasattr(st, "secrets") else None
        root_id, _ = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)
        q = f"'{root_id}' in parents and mimeType='application/vnd.google-apps.folder' and trashed=false"
        resp = service.files().list(q=q, fields="files(id, name)", orderBy="name", pageSize=100, supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
        cidades = []
        for f_it in resp.get("files", []):
            nm = str(f_it.get("name") or "").strip()
            if nm and not nm.startswith("_") and nm != PASTA_CALCULOS_LAUDOS:
                cidades.append({"id": f_it["id"], "name": nm})
        return cidades
    except Exception:
        return []


def drive_carregar_planilhas_cidade_tipologia(service, cidade_folder_id, cidade_nome, tipologia="Casa"):
    """
    Busca e carrega a Planilha-Mãe de uma cidade/tipologia no Drive (suportando tanto cidades comuns
    quanto capitais com subpastas Região/Bairro). Garante a coluna Cidade preenchida em todas as linhas.
    """
    dfs = []
    arqs_lidos = []

    def _scan_pasta(folder_id, depth=0):
        if depth > 4:
            return
        q_sub = f"'{folder_id}' in parents and trashed=false"
        resp = service.files().list(q=q_sub, fields="files(id, name, mimeType)", pageSize=100, supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
        for it in resp.get("files", []):
            nm = str(it.get("name") or "")
            mt = str(it.get("mimeType") or "")
            if mt == "application/vnd.google-apps.folder":
                if nm == PASTA_CALCULOS_LAUDOS:
                    continue
                if _norm_cmp_texto(nm) == _norm_cmp_texto(tipologia):
                    pl_list = drive_listar_planilhas(service, it["id"])
                    if pl_list:
                        arq_pref = next((a for a in pl_list if "planilha_mae" in a["name"].lower()), pl_list[0])
                        buf = drive_baixar_bytes(service, arq_pref["id"])
                        df_p, _, _ = ler_planilha_mae(buf, sheet_name=tipologia)
                        if len(df_p) > 0:
                            df_p["Cidade"] = cidade_nome
                            dfs.append(df_p)
                            arqs_lidos.append(f"{cidade_nome}/{nm}/{arq_pref['name']} ({len(df_p)} amostras)")
                else:
                    _scan_pasta(it["id"], depth + 1)

    _scan_pasta(cidade_folder_id, 0)
    if not dfs:
        return pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO), arqs_lidos
    df_comb = dfs[0]
    for d_extra in dfs[1:]:
        df_comb = mesclar_sem_duplicatas(df_comb, d_extra)
    return df_comb, arqs_lidos


def drive_mesclar_cidades(service, lista_cidades_objs, tipologia="Casa", salvar_mesclada=False):
    """
    Busca as Planilhas-Mãe de múltiplas cidades no Drive (ex.: Santana do Paraíso + Ipatinga),
    mescla sem duplicatas preservando a coluna Cidade e opcionalmente salva em _Bases_Mescladas.
    """
    df_final = None
    relatorio = []
    nomes_cids = []
    for cid_obj in lista_cidades_objs:
        c_nm = cid_obj["name"]
        df_c, lidos_c = drive_carregar_planilhas_cidade_tipologia(service, cid_obj["id"], c_nm, tipologia=tipologia)
        if len(df_c) > 0:
            df_final = df_c if df_final is None else mesclar_sem_duplicatas(df_final, df_c)
            relatorio.extend(lidos_c)
            nomes_cids.append(c_nm)
        else:
            relatorio.append(f"{c_nm}/{tipologia}: nenhuma Planilha-Mãe encontrada")

    salvo_msg = ""
    if salvar_mesclada and df_final is not None and len(df_final) > 0 and len(nomes_cids) >= 2:
        try:
            parent_drive_id = st.secrets.get("DRIVE_FOLDER_ID", None) if hasattr(st, "secrets") else None
            root_id, _ = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)
            mesc_id, _ = drive_garantir_pasta(service, PASTA_BASES_MESCLADAS, parent_id=root_id)
            slug_cids = "_".join(_sanitizar_nome_arquivo(x, "Cid")[:18] for x in nomes_cids[:4])
            nome_arq_m = f"Mesclada_{slug_cids}_{_sanitizar_nome_arquivo(tipologia, 'Imovel')}.xlsx"
            _, ac_m = drive_salvar_planilha(service, mesc_id, nome_arq_m, df_final)
            salvo_msg = f"Planilha mesclada `{PASTA_DRIVE_PADRAO}/{PASTA_BASES_MESCLADAS}/{nome_arq_m}` {ac_m} no Drive."
        except Exception as exc_m:
            salvo_msg = f"Aviso ao salvar planilha mesclada no Drive: {exc_m}"

    return df_final, nomes_cids, relatorio, salvo_msg


# ==============================================================================
# ESTADO INICIAL DO WIZARD (FLUXO GUIADO)
# ==============================================================================
def inicializar_estado():
    defaults = {
        "etapa": 0,  # 0=Início, 1=Software, 2=Avaliando, 3=Pesquisa, 4=Variáveis, 5=Resultado
        "modo_software": "SisReN",
        "modo_avaliando": None,  # "rascunho" ou "manual"
        "avaliando_meta": {
            "endereco": "",
            "cidade": "",
            "regiao": "",
            "bairro": "",
            "tipologia": "Casa",
            "area_principal": 100.0,
            "valor_compra_venda": 0.0,
            "valor_financiado": 0.0,
            "obs_equacao": "",
        },
        "calculo_salvo_drive": False,
        "info_salvamento_drive": "",
        "dados_rascunho_ia": {},
        "df_pesquisa": None,
        "origem_pesquisa": "",
        "vars_selecionadas": [],
        "av_valores_vars": {},
        "ultimo_resultado": None,
        "ultimo_col_y": None,
        "ultimo_df_trab": None,
        "valor_compra_venda_txt": "",
        "valor_financiado_txt": "",
        "rev_resultado": None,
        "rev_df_calculo": None,
        "rev_valor_pleiteado": 0.0,
        "rev_valor_pleiteado_txt": "",
        "ultimo_log_busca_web": None,
        "ultimo_log_enriq_web": "",
        "ultimo_log_detetive": None,
        "ultimo_log_importacao": "",
        "ultimo_log_lote_pdfs": None,
        "df_planilha_mae_drive": None,
        "mae_drive_info": None,
        "usar_planilha_mae": True,
        "df_novos_sessao": None,
        "modo_detetive_auto": True,
        "avisos_rascunho_ia": [],
        "aderencia_web_res": None,
        "aderencia_web_chave": "",
        "mercado_regional_res": None,
        "mercado_regional_chave": "",
        "perfil_modelo_gemini": "🤖 Automático Híbrido (Pro p/ Análises & Revisões + Flash p/ Lotes)",
        "sugestoes_modelos_nbr": [],
        "diag_otimizacao_nbr": None,
        "total_combos_testadas": 0,
        "outliers_desabilitados_map": {},
        "vars_desabilitadas_asterisco": [],
        "tabela_setor_urbano_df": obter_tabela_setor_padrao_df(),
        "tabela_setor_carregada_drive": False,
        "modo_setor_urbano": "Por Bairro",
        "mapa_setor_cidades": {},
        "ultimo_log_setor_bairro": None,
        "ultimo_log_kml": None,
        "ultimo_log_conservacao": None,
        "base_mesclada_cidades": [],
        "drive_cidades_cache": None,
        "modo_busca_valor": "mercado",
        "valor_estipulado_txt": "",
        "valor_estipulado_num": 0.0,
        "tolerancia_busca_pct": 15,
        "_vars_manuais_inited_sig": None,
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
    st.session_state["calculo_salvo_drive"] = False
    st.session_state["info_salvamento_drive"] = ""
    st.session_state["valor_compra_venda_txt"] = ""
    st.session_state["valor_financiado_txt"] = ""
    st.session_state["avaliando_meta"]["valor_compra_venda"] = 0.0
    st.session_state["avaliando_meta"]["valor_financiado"] = 0.0
    st.session_state["ultimo_log_busca_web"] = None
    st.session_state["ultimo_log_enriq_web"] = ""
    st.session_state["ultimo_log_detetive"] = None
    st.session_state["ultimo_log_importacao"] = ""
    st.session_state["ultimo_log_lote_pdfs"] = None
    st.session_state["df_planilha_mae_drive"] = None
    st.session_state["mae_drive_info"] = None
    st.session_state["usar_planilha_mae"] = True
    st.session_state["df_novos_sessao"] = None
    st.session_state["avisos_rascunho_ia"] = []
    st.session_state["aderencia_web_res"] = None
    st.session_state["aderencia_web_chave"] = ""
    st.session_state["mercado_regional_res"] = None
    st.session_state["mercado_regional_chave"] = ""
    st.session_state["sugestoes_modelos_nbr"] = []
    st.session_state["diag_otimizacao_nbr"] = None
    st.session_state["total_combos_testadas"] = 0
    st.session_state["outliers_desabilitados_map"] = {}
    st.session_state["vars_desabilitadas_asterisco"] = []
    st.session_state["modo_setor_urbano"] = "Por Bairro"
    st.session_state["mapa_setor_cidades"] = {}
    st.session_state["ultimo_log_setor_bairro"] = None
    st.session_state["ultimo_log_kml"] = None
    st.session_state["ultimo_log_conservacao"] = None
    st.session_state["avaliando_meta"].pop("renda_ibge_kml", None)
    st.session_state["base_mesclada_cidades"] = []
    st.session_state["modo_busca_valor"] = "mercado"
    st.session_state["valor_estipulado_txt"] = ""
    st.session_state["valor_estipulado_num"] = 0.0
    st.session_state["tolerancia_busca_pct"] = 15
    st.session_state["_vars_manuais_inited_sig"] = None
    st.session_state.pop("wiz_vars_manuais_sel", None)
    st.session_state.pop("wiz_bairros_sel_e4", None)


inicializar_estado()
processar_retorno_oauth()
restaurar_sessao_drive_cookie()
_injetar_js_cookie_drive()


# ==============================================================================
# BARRA LATERAL LIMPA (SUPORTE RÁPIDO)
# ==============================================================================
with st.sidebar:
    st.title("🏛️ AvaliaPro")
    st.caption("Fluxo Guiado • ABNT NBR 14.653-2")

    if st.button("➕ Novo Cálculo", type="primary", use_container_width=True):
        resetar_novo_calculo()
        st.rerun()

    if st.button("⚖️ Revisão / Contestação", use_container_width=True):
        st.session_state["etapa"] = "revisao"
        st.rerun()

    st.divider()
    # Status e Login com Escolha de Conta do Google Drive
    st.markdown("**☁️ Google Drive (Bases & Laudos)**")
    if st.session_state.get("oauth_msg_ok"):
        st.success(st.session_state.pop("oauth_msg_ok"))
    if st.session_state.get("oauth_msg_err"):
        st.error(st.session_state.pop("oauth_msg_err"))

    if st.session_state.get("drive_creds") is not None:
        st.caption(f"✅ Conectado: **{st.session_state.get('drive_email', 'Conta Google')}**")
        auth_url_troca = gerar_url_login_google()
        c_tr1, c_tr2 = st.columns(2)
        if auth_url_troca and DRIVE_LIBS_OK:
            c_tr1.link_button("🔄 Trocar Conta", auth_url_troca, use_container_width=True)
        if c_tr2.button("🚪 Sair", use_container_width=True):
            st.session_state["drive_creds"] = None
            st.session_state["drive_email"] = ""
            st.session_state["_drive_desconectado_manual"] = True
            st.session_state["_drive_cookie_action"] = "clear"
            st.rerun()
    else:
        auth_url_sb = gerar_url_login_google()
        if auth_url_sb and DRIVE_LIBS_OK:
            st.link_button("🔐 Conectar Drive (Escolher Conta)", auth_url_sb, use_container_width=True)
        else:
            st.caption("Drive ainda não conectado (veja Etapa 3).")

    st.divider()
    st.markdown("**🔑 Chave API Gemini (IA)**")
    secret_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    empresa_autorizada = _usuario_eh_empresa()

    if empresa_autorizada and secret_key:
        st.success("✅ **Chave da Empresa ativa** (uso exclusivo da conta autorizada).")
        api_key = secret_key
        with st.expander("Usar outra chave temporariamente", expanded=False):
            chave_override = st.text_input(
                "Chave alternativa (opcional)",
                value="",
                type="password",
                key="sb_key_override",
            )
            if chave_override.strip():
                api_key = chave_override.strip()
    else:
        api_key = st.text_input(
            "Cole a Chave API Gemini da sua empresa",
            value="",
            type="password",
            placeholder="AIza... (gerada no Google AI Studio)",
            key="sb_key_parceiro",
            help="Cada empresa utiliza a própria chave/cota do Google AI Studio para recursos de IA. Os cálculos estatísticos (NBR 14.653) rodam grátis em Python puro.",
        ).strip()
        if st.session_state.get("drive_creds") is None:
            st.caption(
                "🔒 **É da Valiant?** Conecte o Google Drive da empresa acima para liberar a chave paga automaticamente.  \n"
                "🤝 **Outra empresa?** Gere sua própria chave em [aistudio.google.com/apikey](https://aistudio.google.com/apikey)."
            )
        else:
            st.caption(
                "🤝 **Conta parceira conectada:** cada empresa utiliza a própria chave da API do Gemini. "
                "Crie ou gerencie a sua em [aistudio.google.com/apikey](https://aistudio.google.com/apikey)."
            )

    opcoes_perfis = list(PERFIS_MODELO_GEMINI.keys())
    idx_perf = opcoes_perfis.index(st.session_state["perfil_modelo_gemini"]) if st.session_state["perfil_modelo_gemini"] in opcoes_perfis else 0
    st.session_state["perfil_modelo_gemini"] = st.selectbox(
        "🧠 Inteligência Gemini",
        options=opcoes_perfis,
        index=idx_perf,
        help="No modo Automático Híbrido, usa Gemini 2.5 Pro para revisões, buscas e aderência e Gemini 2.5 Flash para enriquecimento em lote.",
    )

    if isinstance(st.session_state["etapa"], int) and st.session_state["etapa"] > 0:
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

    c_l, c_b1, c_b2, c_r = st.columns([0.5, 2, 2, 0.5])
    with c_b1:
        if st.button("➕ NOVO CÁLCULO", type="primary", use_container_width=True):
            resetar_novo_calculo()
            st.rerun()
    with c_b2:
        if st.button("⚖️ REVISÃO / CONTESTAÇÃO DE VALOR", use_container_width=True):
            st.session_state["etapa"] = "revisao"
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
                    pdf_raw_av = pdf_av.read() if pdf_av else None
                    ft_list = [(f.read(), f.type) for f in (fotos_av or [])]
                    dados_ia_bruto = extrair_imovel_de_pdf_e_fotos(
                        api_key=api_key,
                        pdf_bytes=pdf_raw_av,
                        fotos_bytes=ft_list,
                    )
                    dados_ia, avisos_rasc = _enriquecer_extracao_pdf_rascunho(dados_ia_bruto, pdf_bytes=pdf_raw_av)
                    st.session_state["dados_rascunho_ia"] = dados_ia or {}
                    st.session_state["avisos_rascunho_ia"] = avisos_rasc
                    meta = st.session_state["avaliando_meta"]
                    if isinstance(dados_ia, dict):
                        if dados_ia.get("endereco"):
                            meta["endereco"] = str(dados_ia["endereco"])
                        if dados_ia.get("cidade"):
                            meta["cidade"] = str(dados_ia["cidade"])
                        if dados_ia.get("regiao"):
                            meta["regiao"] = str(dados_ia["regiao"])
                        if dados_ia.get("bairro"):
                            meta["bairro"] = str(dados_ia["bairro"])
                        for k_ar in ("area_privativa", "area_total", "area_construida", "area_edificada", "area"):
                            v_ar_ok = _parse_float_seguro(dados_ia.get(k_ar))
                            if v_ar_ok is not None and v_ar_ok > 5:
                                meta["area_principal"] = round(v_ar_ok, 2)
                                break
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

        for av_r in (st.session_state.get("avisos_rascunho_ia") or []):
            st.warning(f"🛡️ {av_r}")
        if st.session_state["dados_rascunho_ia"]:
            with st.expander("🔍 Ver todos os campos extraídos do rascunho pela IA", expanded=False):
                st.json(st.session_state["dados_rascunho_ia"])

    if st.session_state["modo_avaliando"] in ("rascunho", "manual"):
        st.subheader("📝 Identificação do Imóvel Avaliando")
        meta = st.session_state["avaliando_meta"]
        meta["endereco"] = st.text_input(
            "Endereço completo do imóvel avaliando (será o nome da planilha final do laudo)",
            value=meta.get("endereco", ""),
            placeholder="Ex.: Rua Maristela Gomes de Freitas Cardoso, 140",
        )
        c1, c2, c3, c4 = st.columns(4)
        meta["cidade"] = c1.text_input("Cidade", value=meta["cidade"], placeholder="Ex.: Santana do Paraíso ou Belo Horizonte")
        meta["bairro"] = c2.text_input("Bairro", value=meta["bairro"], placeholder="Ex.: Cidade Nova ou Betânia")
        tipos = ["Casa", "Apto", "Lote", "Comercial"]
        idx_tip = tipos.index(meta["tipologia"]) if meta["tipologia"] in tipos else 0
        meta["tipologia"] = c3.selectbox("Tipologia", tipos, index=idx_tip)
        meta["area_principal"] = c4.number_input("Área Principal (m²)", min_value=1.0, value=max(1.0, float(meta.get("area_principal") or 100.0)), step=1.0)

        if eh_capital_brasil(meta["cidade"]):
            meta["regiao"] = st.text_input(
                "🗺️ Região da Capital (obrigatório para separar pastas no Drive: Cidade › Região › Bairro › Tipologia)",
                value=meta.get("regiao", ""),
                placeholder="Ex.: Oeste, Centro-Sul, Pampulha, Zona Sul, Barra da Tijuca...",
            )
            st.caption(
                f"📁 Pasta no Drive (Capital detectada): **`{PASTA_DRIVE_PADRAO} / {meta['cidade'] or 'Capital'} / "
                f"{meta.get('regiao') or 'Regiao Geral'} / {meta.get('bairro') or 'Bairro Geral'} / {meta['tipologia']}`**"
            )
        else:
            meta["regiao"] = ""
            if meta["cidade"].strip():
                st.caption(
                    f"📁 Pasta no Drive: **`{PASTA_DRIVE_PADRAO} / {meta['cidade']} / {meta['tipologia']}`**"
                )

        c5, c6 = st.columns(2)
        with c5:
            cv_init = st.session_state.get("valor_compra_venda_txt", "")
            if not cv_init and float(meta.get("valor_compra_venda", 0.0)) > 0:
                cv_init = fmt_moeda_ptbr(meta["valor_compra_venda"]).replace("R$ ", "")
            cv_txt = st.text_input(
                "Valor Compra & Venda (R$ — pode colar direto do Habitação/SIOPI)",
                value=cv_init,
                placeholder="Ex.: 460.000,00",
                key="input_cv_ptbr",
            )
            st.session_state["valor_compra_venda_txt"] = cv_txt
            v_cv_num, cv_ok = parse_moeda_ptbr(cv_txt)
            meta["valor_compra_venda"] = v_cv_num
            if cv_txt.strip():
                if cv_ok and v_cv_num > 0:
                    st.caption(f"✅ Valor lido: **{fmt_moeda_ptbr(v_cv_num)}**")
                elif not cv_ok:
                    st.error("⚠️ Formato inválido. Cole como `460.000,00`.")

        with c6:
            fin_init = st.session_state.get("valor_financiado_txt", "")
            if not fin_init and float(meta.get("valor_financiado", 0.0)) > 0:
                fin_init = fmt_moeda_ptbr(meta["valor_financiado"]).replace("R$ ", "")
            fin_txt = st.text_input(
                "Valor Proposto a Financiar (R$ — pode colar direto do Habitação/SIOPI)",
                value=fin_init,
                placeholder="Ex.: 312.000,00",
                key="input_fin_ptbr",
            )
            st.session_state["valor_financiado_txt"] = fin_txt
            v_fin_num, fin_ok = parse_moeda_ptbr(fin_txt)
            meta["valor_financiado"] = v_fin_num
            if fin_txt.strip():
                if fin_ok and v_fin_num > 0:
                    st.caption(f"✅ Valor lido: **{fmt_moeda_ptbr(v_fin_num)}**")
                elif not fin_ok:
                    st.error("⚠️ Formato inválido. Cole como `312.000,00`.")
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
    cidade_atual = str(meta.get("cidade") or "").strip()
    regiao_atual = str(meta.get("regiao") or "").strip()
    bairro_atual = str(meta.get("bairro") or "").strip()
    tip_atual = str(meta.get("tipologia") or "Casa").strip()

    st.header("Etapa 3 — Base de Dados da Pesquisa de Mercado")
    st.caption(
        f"Imóvel: **{tip_atual}** em **{bairro_atual or 'Bairro não informado'} — {cidade_atual or 'Cidade não informada'}** | "
        f"Software: **{st.session_state['modo_software']}**"
    )

    def _reconstruir_base_ativa():
        """Reconstrói df_pesquisa respeitando a chavinha Usar Planilha-Mãe + dados novos da sessão."""
        df_mae = st.session_state.get("df_planilha_mae_drive")
        df_nov = st.session_state.get("df_novos_sessao")
        usar_mae = bool(st.session_state.get("usar_planilha_mae", True))
        if usar_mae and df_mae is not None and len(df_mae) > 0:
            if df_nov is not None and len(df_nov) > 0:
                st.session_state["df_pesquisa"] = mesclar_sem_duplicatas(df_mae, df_nov)
            else:
                st.session_state["df_pesquisa"] = df_mae.copy().reset_index(drop=True)
        elif df_nov is not None and len(df_nov) > 0:
            st.session_state["df_pesquisa"] = df_nov.copy().reset_index(drop=True)
        else:
            st.session_state["df_pesquisa"] = None

    def _executar_detetive_com_status(df_alvo, max_rows=15, cols_alvo=None, contexto_titulo="Modo Detetive automático"):
        """Executa o Modo Detetive exibindo indicador ao vivo (st.status + barra de progresso) e salva o resumo."""
        prog_det = st.progress(0.0)
        with st.status(
            f"🕵️ {contexto_titulo}: localizando imóveis em anúncios, Google Maps/Street View e padrão regional...",
            expanded=True,
        ) as st_det:
            def _cb_msg(m):
                st.write(m)
            df_enr, stats_det = enriquecer_planilha_mae_web(
                api_key=api_key,
                df_base=df_alvo,
                cidade_padrao=cidade_atual,
                tipologia_padrao=tip_atual,
                colunas_alvo=cols_alvo,
                max_linhas=max_rows,
                callback_progresso=lambda p: prog_det.progress(min(1.0, p)),
                callback_status=_cb_msg,
            )
            st.write(f"✅ {stats_det['msg']}")
            st_det.update(
                label=(
                    f"✅ Modo Detetive concluído: +{stats_det['celulas_web']} célula(s) Web/Maps · "
                    f"+{stats_det['terrenos_base']} terreno(s) regional"
                ),
                state="complete",
                expanded=True,
            )
        st.session_state["ultimo_log_detetive"] = stats_det
        return df_enr, stats_det

    def _integrar_dados_importados(df_novos_raw, modo_integracao, origem_lbl, salvar_no_drive=True):
        """Aplica explicitamente Somar vs. Usar apenas estes, roda Modo Detetive automático e sincroniza Drive."""
        df_pad = padronizar_para_planilha_mae(
            df_novos_raw,
            cidade_default=cidade_atual,
            tipologia_default=tip_atual,
            origem_default=origem_lbl,
        )
        n_rec = len(df_pad)

        # Roda Modo Detetive automaticamente nos novos dados (se ligado)
        if st.session_state.get("modo_detetive_auto", True) and n_rec > 0:
            df_pad, _ = _executar_detetive_com_status(
                df_pad,
                max_rows=min(15, n_rec),
                contexto_titulo=f"Modo Detetive automático ({origem_lbl})",
            )

        # Padroniza automaticamente o Setor Urbano por Bairro seguindo a Tabela Oficial + IA (inclusive dados existentes!)
        if n_rec > 0 and "Bairro" in df_pad.columns:
            df_pad, tab_s_upd, res_set_auto = padronizar_setor_urbano_por_bairro(
                df_pad,
                st.session_state.get("tabela_setor_urbano_df"),
                cidade_padrao=cidade_atual,
                api_key=api_key,
                usar_ia_novos=bool(api_key),
                sobrescrever_existentes=True,
            )
            st.session_state["tabela_setor_urbano_df"] = tab_s_upd
            st.session_state["ultimo_log_setor_bairro"] = res_set_auto
            if res_set_auto.get("bairros_ia", 0) > 0:
                srv_ts, _ = obter_servico_drive()
                if srv_ts is not None:
                    drive_salvar_tabela_setor(srv_ts, tab_s_upd)

        if "Somar" in modo_integracao:
            st.session_state["usar_planilha_mae"] = True
            df_antes_base = st.session_state.get("df_pesquisa")
            n_antes = len(df_antes_base) if df_antes_base is not None else 0
            df_nov_ant = st.session_state.get("df_novos_sessao")
            st.session_state["df_novos_sessao"] = (
                mesclar_sem_duplicatas(df_nov_ant, df_pad) if df_nov_ant is not None else df_pad.copy()
            )
            _reconstruir_base_ativa()
            # Reaplica estimativa regional na base inteira somada (agora com mais amostras para aprender!)
            if st.session_state["df_pesquisa"] is not None:
                df_comb_est, n_tb = estimar_terreno_padrao_regional(
                    st.session_state["df_pesquisa"], cidade_padrao=cidade_atual, tipologia_padrao=tip_atual
                )
                st.session_state["df_pesquisa"] = df_comb_est
                if n_tb > 0 and st.session_state.get("ultimo_log_detetive"):
                    st.session_state["ultimo_log_detetive"]["terrenos_base"] += n_tb
            n_depois = len(st.session_state["df_pesquisa"]) if st.session_state["df_pesquisa"] is not None else 0
            n_somados = max(0, n_depois - n_antes)
            n_dups = max(0, n_rec - n_somados)
            st.session_state["origem_pesquisa"] = (
                f"Planilha-Mãe + {origem_lbl}" if st.session_state.get("df_planilha_mae_drive") is not None else origem_lbl
            )
            resumo_imp = (
                f"📊 **Base ativa: {n_depois} amostras** "
                f"({n_antes} anteriores + **{n_somados} novas somadas** de {origem_lbl} · {n_dups} duplicata(s) ignorada(s))."
            )
        else:
            st.session_state["usar_planilha_mae"] = False
            st.session_state["df_novos_sessao"] = df_pad.copy()
            st.session_state["df_pesquisa"] = df_pad.copy()
            st.session_state["origem_pesquisa"] = f"Somente {origem_lbl} (Planilha-Mãe desabilitada)"
            resumo_imp = (
                f"🔄 **Usando apenas estes dados neste cálculo:** **{n_rec} amostras** de {origem_lbl} "
                "(a Planilha-Mãe do Drive foi desabilitada apenas para este cálculo e continua intacta)."
            )

        if salvar_no_drive:
            srv_d, _ = obter_servico_drive()
            if srv_d is not None:
                try:
                    nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(
                        srv_d,
                        cidade_atual or "Geral",
                        tip_atual,
                        df_pad,
                        origem_tag=origem_lbl,
                        regiao=regiao_atual,
                        bairro=bairro_atual,
                    )
                    resumo_imp += f"  \n☁️ Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} no Drive (**{tot_m}** amostras acumuladas)."
                except Exception as e_drv:
                    resumo_imp += f"  \n⚠️ Aviso ao sincronizar Drive: {e_drv}"

        st.session_state["ultimo_log_importacao"] = resumo_imp

    # ==================================================================
    # FAIXA TOPO: PLANILHA-MÃE DO DRIVE (CARREGAMENTO AUTOMÁTICO + CHAVE)
    # ==================================================================
    chave_pasta_atual = f"{_norm_cmp_texto(cidade_atual)}|{_norm_cmp_texto(regiao_atual)}|{_norm_cmp_texto(bairro_atual)}|{tip_atual}"
    service_drv, err_drive = obter_servico_drive()

    if service_drv is None:
        auth_url = gerar_url_login_google()
        if auth_url and DRIVE_LIBS_OK:
            c_dr1, c_dr2 = st.columns([2.6, 1.2])
            c_dr1.info("☁️ **Google Drive desconectado.** Conecte para carregar e alimentar sua Planilha-Mãe automaticamente.")
            c_dr2.link_button("🔐 Conectar Drive (Escolher Conta)", auth_url, type="primary", use_container_width=True)
        else:
            st.info(f"☁️ **Google Drive:** {err_drive}")
    else:
        mae_info = st.session_state.get("mae_drive_info")
        precisa_checar_drive = (mae_info is None) or (mae_info.get("chave") != chave_pasta_atual)
        if precisa_checar_drive:
            try:
                _, destino_id, _, caminho_drv = drive_garantir_arvore_cidade(
                    service_drv,
                    cidade_atual or "Geral",
                    tipologia=tip_atual,
                    regiao=regiao_atual,
                    bairro=bairro_atual,
                )
                arqs_drv = drive_listar_planilhas(service_drv, destino_id)
                if arqs_drv:
                    # Prioriza Planilha_Mae_* da tipologia atual
                    arq_pref = next(
                        (a for a in arqs_drv if "planilha_mae" in a["name"].lower() and tip_atual.lower() in a["name"].lower()),
                        arqs_drv[0],
                    )
                    buf_m = drive_baixar_bytes(service_drv, arq_pref["id"])
                    df_mae_load, _, _ = ler_planilha_mae(buf_m, sheet_name=tip_atual)
                    st.session_state["df_planilha_mae_drive"] = df_mae_load
                    st.session_state["mae_drive_info"] = {
                        "chave": chave_pasta_atual,
                        "existe": True,
                        "nome": arq_pref["name"],
                        "caminho": f"{PASTA_DRIVE_PADRAO}/{caminho_drv}",
                        "n": len(df_mae_load),
                        "arquivos": arqs_drv,
                    }
                    # Carrega automaticamente na base ativa se usar_planilha_mae estiver ligado
                    if st.session_state.get("usar_planilha_mae", True):
                        _reconstruir_base_ativa()
                        if not st.session_state.get("origem_pesquisa"):
                            st.session_state["origem_pesquisa"] = f"Planilha-Mãe Drive ({arq_pref['name']})"
                else:
                    st.session_state["df_planilha_mae_drive"] = None
                    st.session_state["mae_drive_info"] = {
                        "chave": chave_pasta_atual,
                        "existe": False,
                        "nome": "",
                        "caminho": f"{PASTA_DRIVE_PADRAO}/{caminho_drv}",
                        "n": 0,
                        "arquivos": [],
                    }
            except Exception as exc_d:
                st.warning(f"Não foi possível consultar a pasta do Drive agora: {exc_d}")

        mae_info = st.session_state.get("mae_drive_info") or {}
        if mae_info.get("existe"):
            c_m1, c_m2, c_m3 = st.columns([2.4, 1.3, 0.9])
            if st.session_state.get("usar_planilha_mae", True):
                c_m1.success(
                    f"✅ **Planilha-Mãe carregada automaticamente ({mae_info['n']} amostras)**  \n"
                    f"📁 `{mae_info['caminho']}/{mae_info['nome']}`"
                )
            else:
                c_m1.warning(
                    f"⏸️ **Planilha-Mãe desabilitada neste cálculo ({mae_info['n']} amostras no Drive)**  \n"
                    f"📁 `{mae_info['caminho']}/{mae_info['nome']}` (seus dados no Drive continuam salvos)"
                )
            novo_usar_mae = c_m2.toggle(
                "Usar Planilha-Mãe neste cálculo",
                value=bool(st.session_state.get("usar_planilha_mae", True)),
                key="wiz_toggle_mae",
            )
            if novo_usar_mae != bool(st.session_state.get("usar_planilha_mae", True)):
                st.session_state["usar_planilha_mae"] = novo_usar_mae
                _reconstruir_base_ativa()
                st.rerun()
            if c_m3.button("🔄 Recarregar", use_container_width=True, help="Busca novamente a Planilha-Mãe no Drive"):
                st.session_state["mae_drive_info"] = None
                st.rerun()
        elif mae_info:
            st.info(
                f"📁 **Pasta pronta no Drive:** `{mae_info.get('caminho', PASTA_DRIVE_PADRAO)}` *(ainda sem Planilha-Mãe salva)*. "
                "Os primeiros dados que você enviar ou buscar abaixo já criam a Planilha-Mãe automaticamente aqui."
            )

    # Carrega tabela oficial de Setor Urbano salva no Drive (1x por sessão)
    if service_drv is not None and not st.session_state.get("tabela_setor_carregada_drive"):
        tab_load, _ = drive_carregar_tabela_setor(service_drv)
        st.session_state["tabela_setor_urbano_df"] = tab_load
        st.session_state["tabela_setor_carregada_drive"] = True

    # ==================================================================
    # MESCLAR BASES DE MÚLTIPLAS CIDADES NO DRIVE (CIDADES PEQUENAS / REGIÃO)
    # ==================================================================
    if service_drv is not None:
        with st.expander("🔗 Mesclar Bases de Múltiplas Cidades do Drive (ex.: Santana do Paraíso + Ipatinga)", expanded=bool(st.session_state.get("base_mesclada_cidades"))):
            st.caption(
                "Ideal para cidades pequenas ou tipologias com poucas amostras (ex.: apartamentos em Santana do Paraíso + Ipatinga). "
                "O robô busca automaticamente a Planilha-Mãe de cada cidade escolhida no Drive, junta tudo preservando a coluna `Cidade` "
                "e depois na Etapa 4 você pode usar o **Setor Urbano por Cidade** (ex.: Santana = 1, Ipatinga = 2) ou **Por Bairro**."
            )
            if st.session_state.get("drive_cidades_cache") is None:
                st.session_state["drive_cidades_cache"] = drive_listar_cidades_bases(service_drv)
            cids_drv_list = st.session_state.get("drive_cidades_cache") or []
            c_mc1, c_mc2, c_mc3 = st.columns([2.2, 1.0, 0.8])
            nomes_cids_disp = [c["name"] for c in cids_drv_list]
            def_cids_mesc = [c for c in nomes_cids_disp if _norm_cidade_setor(c) == _norm_cidade_setor(cidade_atual)]
            cids_escolhidas_mesc = c_mc1.multiselect(
                "Selecione as cidades do Drive que deseja mesclar:",
                options=nomes_cids_disp,
                default=def_cids_mesc,
                key="wiz_mesclar_cids_sel",
            )
            tips_mesc = ["Casa", "Apto", "Lote", "Comercial"]
            idx_tm = tips_mesc.index(tip_atual) if tip_atual in tips_mesc else 0
            tip_mesc = c_mc2.selectbox("Tipologia:", tips_mesc, index=idx_tm, key="wiz_mesclar_tip")
            if c_mc3.button("🔄 Listar Pastas", use_container_width=True, key="wiz_refresh_cids_drv"):
                st.session_state["drive_cidades_cache"] = drive_listar_cidades_bases(service_drv)
                st.rerun()

            salvar_mesc_drv = st.checkbox(
                f"Salvar também uma cópia desta nova planilha mesclada em `{PASTA_DRIVE_PADRAO}/{PASTA_BASES_MESCLADAS}/`",
                value=True,
                key="wiz_chk_salvar_mesc",
            )
            if st.button("🔗 Buscar no Drive e Criar Planilha Mesclada Agora", type="primary", use_container_width=True, key="wiz_btn_mesclar_cids"):
                if len(cids_escolhidas_mesc) < 2:
                    st.warning("Selecione pelo menos **2 cidades** para criar a planilha mesclada.")
                else:
                    objs_sel = [c for c in cids_drv_list if c["name"] in cids_escolhidas_mesc]
                    with st.status(f"🔗 Buscando bases de {', '.join(cids_escolhidas_mesc)} ({tip_mesc}) no Drive...", expanded=True) as st_mesc:
                        df_mesc, cids_ok, rel_mesc, msg_salvo_m = drive_mesclar_cidades(
                            service_drv, objs_sel, tipologia=tip_mesc, salvar_mesclada=salvar_mesc_drv
                        )
                        for rl in rel_mesc:
                            st.write(f"• {rl}")
                        if df_mesc is not None and len(df_mesc) > 0:
                            df_mesc, tab_s_m, res_sm = padronizar_setor_urbano_por_bairro(
                                df_mesc,
                                st.session_state.get("tabela_setor_urbano_df"),
                                cidade_padrao=cidade_atual,
                                api_key=api_key,
                                usar_ia_novos=bool(api_key),
                                sobrescrever_existentes=True,
                            )
                            st.session_state["tabela_setor_urbano_df"] = tab_s_m
                            st.session_state["ultimo_log_setor_bairro"] = res_sm
                            st.session_state["usar_planilha_mae"] = False
                            st.session_state["df_novos_sessao"] = df_mesc.copy()
                            st.session_state["df_pesquisa"] = df_mesc.copy()
                            st.session_state["base_mesclada_cidades"] = list(cids_ok)
                            st.session_state["origem_pesquisa"] = f"Base Mesclada Drive ({' + '.join(cids_ok)} • {tip_mesc})"
                            st.session_state["ultimo_log_importacao"] = (
                                f"🔗 **Planilha Mesclada criada com {len(df_mesc)} amostras** de **{' + '.join(cids_ok)}** ({tip_mesc})."
                                + (f"  \n☁️ {msg_salvo_m}" if msg_salvo_m else "")
                            )
                            st_mesc.update(label=f"✅ Planilha mesclada pronta: {len(df_mesc)} amostras!", state="complete", expanded=False)
                            st.rerun()
                        else:
                            st_mesc.update(label="⚠️ Nenhuma Planilha-Mãe encontrada para as cidades/tipologia escolhidas.", state="error", expanded=True)

    # ==================================================================
    # BLOCO 1: ADICIONAR DADOS (EXCEL, SISREN/SISDEA, LAUDOS PDF MISTURADOS)
    # ==================================================================
    st.subheader("1️⃣ Adicionar seus dados (Excel, SisReN/SisDEA, PDF do SisReN ou Laudos PDF)")
    tab_xlsx, tab_sisren, tab_pdf_sisren, tab_pdfs = st.tabs([
        "📤 Subir Excel (.xlsx)",
        "📋 Colar do SisReN / SisDEA (Ctrl+C)",
        "📑 Importar PDF do SisReN",
        "📂 Importar Laudos Prontos (PDF — aceita misturados)",
    ])

    with tab_xlsx:
        arq_xlsx = st.file_uploader("Envie sua planilha Excel (.xlsx)", type=["xlsx"], key="wiz_up_xlsx")
        if arq_xlsx is not None:
            xls_tmp = pd.ExcelFile(arq_xlsx)
            aba_padrao = tip_atual if tip_atual in xls_tmp.sheet_names else xls_tmp.sheet_names[0]
            aba_esc = st.selectbox("Aba da planilha:", xls_tmp.sheet_names, index=xls_tmp.sheet_names.index(aba_padrao))
            modo_x = st.radio(
                "O que fazer com os dados deste Excel?",
                [
                    "➕ Somar à base ativa (Planilha-Mãe + este Excel)",
                    "🔄 Usar apenas este Excel neste cálculo",
                ],
                horizontal=True,
                key="wiz_modo_xlsx",
            )
            salvar_drv_x = True
            if "apenas" in modo_x:
                salvar_drv_x = st.checkbox("Também guardar estas amostras na Planilha-Mãe do Drive para o futuro", value=True, key="wiz_salva_drv_x")

            if st.button("✅ Carregar Excel na Base", type="primary", key="wiz_btn_xlsx"):
                df_x, _, _ = ler_planilha_mae(arq_xlsx, sheet_name=aba_esc)
                vars_ast_x = list(df_x.attrs.get("vars_desabilitadas_ast") or [])
                if vars_ast_x:
                    st.session_state["vars_desabilitadas_asterisco"] = sorted(set(vars_ast_x))
                _integrar_dados_importados(df_x, modo_x, f"Excel ({arq_xlsx.name})", salvar_no_drive=salvar_drv_x)
                st.rerun()

    with tab_sisren:
        st.caption("No SisReN ou SisDEA, selecione a tabela inteira, dê Ctrl+C e cole abaixo. O Modo Detetive completará automaticamente as variáveis que faltarem.")
        texto_sisren = st.text_area("Cole aqui o bloco copiado do SisReN / SisDEA:", height=125, key="wiz_sisren_txt")
        if texto_sisren.strip():
            try:
                df_raw = pd.read_csv(io.StringIO(texto_sisren.strip()), sep="\t", header=None, dtype=str)
                primeira_linha_str = [str(x).strip() for x in df_raw.iloc[0].tolist()] if len(df_raw) > 0 else []
                tem_cabecalho_colado = any(
                    any(k in s.upper() for k in ("ENDERE", "VALOR UNIT", "AREA", "ÁREA", "BAIRRO"))
                    for s in primeira_linha_str
                )
                vars_ast_coladas = []
                if tem_cabecalho_colado and len(df_raw) > 1:
                    for idx_h, h_txt in enumerate(primeira_linha_str):
                        if h_txt.lstrip().startswith("*"):
                            vars_ast_coladas.append(idx_h)
                    df_raw = df_raw.iloc[1:].reset_index(drop=True)

                col0_sample = df_raw.iloc[:5, 0].astype(str).str.replace("*", "", regex=False).str.strip()
                tem_col_dado = col0_sample.str.isdigit().mean() >= 0.8
                habilitado_series = pd.Series([True] * len(df_raw), index=df_raw.index)
                if tem_col_dado:
                    mask_ast = df_raw.iloc[:, 0].astype(str).str.contains(r"\*", regex=True, na=False)
                    n_ast = int(mask_ast.sum())
                    if n_ast > 0:
                        st.info(
                            f"📌 Detectados **{len(df_raw) - n_ast} dados habilitados** e **{n_ast} desabilitados com `*`** (padrão SisReN). "
                            "Todos são preservados na coluna **`Habilitado`** para você poder respeitar os `*` ou deixar o robô testar habilitar/desabilitar."
                        )
                        habilitado_series = (~mask_ast).astype(bool)

                opcoes_padrao = [
                    "Dado (Ignorar)", "Endereço", "Complemento", "Bairro", "Informante", "Telefone",
                    "Área Total (m²)", "Área Privativa (m²)", "Área Terreno (m²)", "Dormitórios",
                    "Estado de Conservação", "Padrão de Acabamento", "Setor Urbano",
                    "Relação Terreno/Construção", "Renda Censitária (IBGE)", "PGV Prefeitura",
                    "Suítes", "Total Geral de Vagas", "Varanda", "Andar", "Elevador",
                    "Infra Lazer", "Idade Aparente", "Oferta/Transação",
                    "Valor Unitário (R$/m²)", "Outra / Ignorar",
                ]
                cols_texto = {"Dado (Ignorar)", "Endereço", "Complemento", "Bairro", "Informante", "Telefone", "Outra / Ignorar", "Habilitado"}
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
                    amostra_v = (primeira_linha_str[ci][:20] if tem_cabecalho_colado and ci < len(primeira_linha_str) else (str(df_raw.iloc[0, ci])[:20] if len(df_raw) > 0 else ""))
                    escolha = cols_map_ui[ci % len(cols_map_ui)].selectbox(
                        f"Col {ci + 1} ({amostra_v})", opcoes_padrao, index=default_idx, key=f"wiz_sis_c_{ci}"
                    )
                    nomes_cols.append(escolha)

                vars_ast_nomes = [nomes_cols[i_a] for i_a in vars_ast_coladas if i_a < len(nomes_cols) and nomes_cols[i_a] not in cols_texto]
                df_raw.columns = nomes_cols
                cols_manter = [c for c in df_raw.columns if c not in ("Dado (Ignorar)", "Outra / Ignorar")]
                df_limpo = df_raw[cols_manter].copy()
                df_limpo["Habilitado"] = habilitado_series.values
                for c in df_limpo.columns:
                    if c not in cols_texto:
                        df_limpo[c] = _normalizar_num_ptbr(df_limpo[c])

                modo_s = st.radio(
                    "O que fazer com esta tabela colada?",
                    [
                        "➕ Somar à base ativa (Planilha-Mãe + tabela SisReN)",
                        "🔄 Usar apenas esta tabela neste cálculo",
                    ],
                    horizontal=True,
                    key="wiz_modo_sis",
                )
                salvar_drv_s = True
                if "apenas" in modo_s:
                    salvar_drv_s = st.checkbox("Também guardar estas amostras na Planilha-Mãe do Drive para o futuro", value=True, key="wiz_salva_drv_s")

                if st.button("✅ Carregar Tabela do SisReN / SisDEA", type="primary", key="wiz_btn_sis"):
                    if vars_ast_nomes:
                        st.session_state["vars_desabilitadas_asterisco"] = sorted(set(vars_ast_nomes))
                    _integrar_dados_importados(df_limpo, modo_s, "SisReN/SisDEA", salvar_no_drive=salvar_drv_s)
                    st.rerun()
            except Exception as exc:
                st.error(f"Não consegui ler o texto colado: {exc}")

    with tab_pdf_sisren:
        st.caption(
            "Suba o PDF de tabela de dados gerado pelo **SisReN Windows** (mesmo dividido em várias páginas). "
            "O robô junta todas as colunas automaticamente pelo nº do `Dado`, preserva os itens e variáveis com `*` "
            "e já libera o download pronto em **Excel (.xlsx)**."
        )
        arq_pdf_sis = st.file_uploader("Envie o PDF exportado do SisReN (.pdf)", type=["pdf"], key="wiz_up_pdf_sisren")
        if arq_pdf_sis is not None:
            pdf_sis_bytes = arq_pdf_sis.read()
            df_mae_ps, df_limpo_ps, info_ps = ler_pdf_tabela_sisren(
                pdf_sis_bytes, cidade_default=cidade_atual, tipologia_default=tip_atual
            )
            if not info_ps.get("sucesso"):
                st.error(info_ps.get("erro", "Não foi possível ler este PDF como tabela do SisReN."))
            else:
                st.success(
                    f"✅ **PDF do SisReN lido e reconstruído:** **{info_ps['n_total']} dados** "
                    f"(**{info_ps['n_habilitados']} habilitados** · **{info_ps['n_desabilitados']} desabilitados com `*`**"
                    + (f": Dados {', '.join(str(x) for x in info_ps['dados_desabilitados'])}" if info_ps["dados_desabilitados"] else "")
                    + ")"
                    + (f"  \n📌 Variáveis marcadas com `*`: **{', '.join(info_ps['vars_desabilitadas_ast'])}**" if info_ps["vars_desabilitadas_ast"] else "")
                )
                st.dataframe(df_limpo_ps.head(12), use_container_width=True, hide_index=True)

                xlsx_ps_bytes = gerar_excel_de_pdf_sisren(df_limpo_ps, df_mae_ps)
                nome_xlsx_ps = f"{_sanitizar_nome_arquivo(os.path.splitext(arq_pdf_sis.name)[0], 'Dados_SisReN')}_Organizado.xlsx"

                modo_ps = st.radio(
                    "O que fazer com os dados deste PDF do SisReN?",
                    [
                        "➕ Somar à base ativa (Planilha-Mãe + PDF SisReN)",
                        "🔄 Usar apenas este PDF do SisReN neste cálculo",
                    ],
                    horizontal=True,
                    key="wiz_modo_pdf_sis",
                )
                salvar_drv_ps = True
                if "apenas" in modo_ps:
                    salvar_drv_ps = st.checkbox(
                        "Também guardar estas amostras na Planilha-Mãe do Drive para o futuro",
                        value=True,
                        key="wiz_salva_drv_ps",
                    )

                c_ps1, c_ps2 = st.columns(2)
                c_ps1.download_button(
                    f"⬇️ Baixar em Excel Organizado ({nome_xlsx_ps})",
                    data=xlsx_ps_bytes,
                    file_name=nome_xlsx_ps,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="wiz_dl_pdf_sisren",
                )
                if c_ps2.button("✅ Carregar PDF do SisReN na Base", type="primary", use_container_width=True, key="wiz_btn_pdf_sisren"):
                    if info_ps.get("vars_desabilitadas_ast"):
                        st.session_state["vars_desabilitadas_asterisco"] = sorted(set(info_ps["vars_desabilitadas_ast"]))
                    _integrar_dados_importados(df_mae_ps, modo_ps, f"PDF SisReN ({arq_pdf_sis.name})", salvar_no_drive=salvar_drv_ps)
                    st.rerun()

    with tab_pdfs:
        st.caption(
            "Pode subir vários laudos PDF misturados de cidades/tipologias diferentes: o robô separa automaticamente — "
            "**só entram no cálculo atual os da mesma cidade e tipologia**, e os outros são arquivados nas respectivas pastas do Drive sem contaminar seu cálculo."
        )
        pdfs_lote = st.file_uploader("Suba laudos prontos em PDF (pode misturar cidades/tipologias)", type=["pdf"], accept_multiple_files=True, key="wiz_pdfs_lote")
        arquivar_outros = st.checkbox(
            "Arquivar automaticamente no Google Drive os laudos de outras cidades/tipologias (sem incluir no cálculo atual)",
            value=True,
            key="wiz_arq_outros_pdfs",
        )
        if st.button("🤖 Ler e Separar Laudos PDF por Cidade / Tipologia", type="primary"):
            if not api_key:
                st.warning("Informe sua Chave API Gemini na barra lateral.")
            elif not pdfs_lote:
                st.warning("Selecione ao menos um PDF.")
            else:
                compativeis = []
                outros_grupos = {}  # (cidade, regiao, bairro, tipologia) -> list of dicts
                log_linhas = []
                prog = st.progress(0.0)
                with st.status(f"📂 Lendo e separando {len(pdfs_lote)} laudo(s) PDF...", expanded=True) as st_pdf:
                    for i_p, pdf_f in enumerate(pdfs_lote):
                        st.write(f"📄 Lendo ({i_p + 1}/{len(pdfs_lote)}): `{pdf_f.name}`...")
                        try:
                            d = extrair_imovel_de_pdf_e_fotos(api_key=api_key, pdf_bytes=pdf_f.read()) or {}
                            d["Informante"] = "Laudo Próprio"
                            cid_pdf = str(d.get("cidade") or d.get("Cidade") or "").strip()
                            reg_pdf = str(d.get("regiao") or d.get("Região") or "").strip()
                            bai_pdf = str(d.get("bairro") or d.get("Bairro") or "").strip()
                            tip_pdf = _canon_tipologia(d.get("tipologia") or d.get("Tipologia") or tip_atual)

                            mesma_cid = (not cidade_atual) or (not cid_pdf) or (_norm_cmp_texto(cid_pdf) == _norm_cmp_texto(cidade_atual))
                            mesma_tip = (tip_pdf == _canon_tipologia(tip_atual))

                            if mesma_cid and mesma_tip:
                                compativeis.append(d)
                                log_linhas.append({"Arquivo": pdf_f.name, "Cidade": cid_pdf or cidade_atual, "Tipologia": tip_pdf, "Destino": "✅ Entrou no cálculo atual"})
                            else:
                                chave_o = (cid_pdf or "Outros", reg_pdf, bai_pdf, tip_pdf)
                                outros_grupos.setdefault(chave_o, []).append(d)
                                log_linhas.append({
                                    "Arquivo": pdf_f.name,
                                    "Cidade": cid_pdf or "Não identificada",
                                    "Tipologia": tip_pdf,
                                    "Destino": "📁 Arquivado em outra pasta do Drive" if arquivar_outros else "⏭️ Ignorado (outra cidade/tipologia)",
                                })
                        except Exception as exc:
                            log_linhas.append({"Arquivo": pdf_f.name, "Cidade": "—", "Tipologia": "—", "Destino": f"⚠️ Erro: {exc}"})
                        prog.progress((i_p + 1) / len(pdfs_lote))

                    # Arquiva laudos de outras cidades/tipologias nas pastas certas do Drive (se conectado)
                    n_arquivados_drv = 0
                    if arquivar_outros and outros_grupos:
                        srv_o, _ = obter_servico_drive()
                        if srv_o is not None:
                            for (c_o, r_o, b_o, t_o), lista_o in outros_grupos.items():
                                try:
                                    st.write(f"☁️ Arquivando {len(lista_o)} laudo(s) de **{c_o} / {t_o}** na pasta correta do Drive...")
                                    drive_alimentar_planilha_mae(
                                        srv_o, c_o, t_o, pd.DataFrame(lista_o), origem_tag="Laudo PDF", regiao=r_o, bairro=b_o
                                    )
                                    n_arquivados_drv += len(lista_o)
                                except Exception:
                                    pass

                    st_pdf.update(
                        label=f"✅ Triagem concluída: {len(compativeis)} no cálculo atual · {sum(len(v) for v in outros_grupos.values())} de outras cidades/tipologias",
                        state="complete",
                        expanded=True,
                    )

                st.session_state["ultimo_log_lote_pdfs"] = {
                    "compativeis": len(compativeis),
                    "outros": sum(len(v) for v in outros_grupos.values()),
                    "arquivados_drv": n_arquivados_drv,
                    "tabela": log_linhas,
                }
                if compativeis:
                    _integrar_dados_importados(
                        pd.DataFrame(compativeis),
                        "➕ Somar à base ativa",
                        "Laudos PDF",
                        salvar_no_drive=True,
                    )
                st.rerun()

    # ==================================================================
    # BLOCO 2: BUSCAR NOVOS DADOS NA WEB + MODO DETETIVE / COMPLETAR LACUNAS
    # ==================================================================
    st.divider()
    col_acao1, col_acao2 = st.columns(2)

    with col_acao1:
        with st.expander("🔎 Buscar Novos Dados na Internet (Automático + Anúncio)", expanded=True):
            st.markdown("**🌐 1. Varredura Automática na Internet (Imobiliárias e Portais)**")
            qtd_busca_web = st.slider(
                "Quantos novos imóveis comparáveis tentar buscar?",
                min_value=5,
                max_value=20,
                value=10,
                step=5,
                key="wiz_qtd_busca_web",
            )
            if st.button("🌐 Buscar Novos Dados na Internet Agora", type="primary", use_container_width=True):
                if not api_key:
                    st.warning("Informe sua Chave API Gemini na barra lateral esquerda.")
                elif not cidade_atual:
                    st.warning("Informe ao menos a **Cidade** na Etapa 2 para o robô buscar imóveis na internet.")
                else:
                    local_lbl = " — ".join([x for x in [bairro_atual, cidade_atual] if x])
                    with st.status(f"🌐 Buscando novos dados na internet ({tip_atual} em {local_lbl})...", expanded=True) as status_busca:
                        st.write(f"🔎 Varrendo portais (ZAP, VivaReal, OLX, Imovelweb) e imobiliárias locais para **{tip_atual}** em **{local_lbl}**...")
                        df_web_novos, fontes_b, usou_w, aviso_w = buscar_novos_dados_web(
                            api_key=api_key,
                            cidade=cidade_atual,
                            bairro=bairro_atual,
                            tipologia=tip_atual,
                            area_ref=meta.get("area_principal") or 100.0,
                            qtd_desejada=qtd_busca_web,
                            regiao=regiao_atual,
                        )
                        n_encontrados = len(df_web_novos)
                        if aviso_w:
                            st.warning(aviso_w)

                        if n_encontrados == 0:
                            status_busca.update(label="⚠️ Nenhum anúncio novo completo encontrado nesta varredura.", state="error", expanded=True)
                            st.session_state["ultimo_log_busca_web"] = {
                                "encontrados": 0,
                                "integrados": 0,
                                "duplicados": 0,
                                "total_base": len(st.session_state["df_pesquisa"]) if st.session_state["df_pesquisa"] is not None else 0,
                                "fontes": fontes_b,
                                "drive_msg": "",
                                "local": local_lbl,
                            }
                        else:
                            st.write(f"📦 **{n_encontrados} imóvel(is)** encontrado(s). Aplicando padrão regional de terreno e integrando à base...")
                            n_antes = len(st.session_state["df_pesquisa"]) if st.session_state["df_pesquisa"] is not None else 0
                            df_nov_ant = st.session_state.get("df_novos_sessao")
                            st.session_state["df_novos_sessao"] = (
                                mesclar_sem_duplicatas(df_nov_ant, df_web_novos) if df_nov_ant is not None else df_web_novos.copy()
                            )
                            _reconstruir_base_ativa()
                            if st.session_state["df_pesquisa"] is not None:
                                st.session_state["df_pesquisa"], _ = estimar_terreno_padrao_regional(
                                    st.session_state["df_pesquisa"], cidade_padrao=cidade_atual, tipologia_padrao=tip_atual
                                )
                            n_depois = len(st.session_state["df_pesquisa"]) if st.session_state["df_pesquisa"] is not None else 0
                            n_integrados = max(0, n_depois - n_antes)
                            n_duplicados = max(0, n_encontrados - n_integrados)

                            if not st.session_state.get("origem_pesquisa"):
                                st.session_state["origem_pesquisa"] = "Busca Automática na Internet"
                            elif "Busca Automática" not in st.session_state["origem_pesquisa"]:
                                st.session_state["origem_pesquisa"] += " + Busca Automática Web"

                            drive_msg_b = ""
                            srv_b, _ = obter_servico_drive()
                            if srv_b is not None and n_integrados > 0:
                                try:
                                    st.write("☁️ Sincronizando os novos dados com a Planilha-Mãe no Google Drive...")
                                    nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(
                                        srv_b,
                                        cidade_atual or "Geral",
                                        tip_atual,
                                        df_web_novos,
                                        origem_tag="Busca Automática Web",
                                        regiao=regiao_atual,
                                        bairro=bairro_atual,
                                    )
                                    drive_msg_b = f"Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} no Drive (**{tot_m}** amostras)."
                                except Exception as e_drv:
                                    drive_msg_b = f"Aviso ao sincronizar Drive: {e_drv}"

                            st.write(
                                f"✅ **+{n_integrados} dado(s) novo(s) integraram a base!** "
                                f"({n_encontrados} encontrado(s) · {n_duplicados} já existia(m) · total: **{n_depois}**)"
                            )
                            status_busca.update(
                                label=f"✅ Busca web concluída: +{n_integrados} novos dados integraram a base (total: {n_depois})",
                                state="complete",
                                expanded=True,
                            )
                            st.session_state["ultimo_log_busca_web"] = {
                                "encontrados": n_encontrados,
                                "integrados": n_integrados,
                                "duplicados": n_duplicados,
                                "total_base": n_depois,
                                "fontes": fontes_b,
                                "drive_msg": drive_msg_b,
                                "local": local_lbl,
                            }
                            st.rerun()

            st.divider()
            st.markdown("**🕵️ 2. Adicionar Anúncio (com Modo Detetive para rua/terreno)**")
            termo_q = f"{tip_atual} à venda {bairro_atual} {cidade_atual}".strip()
            q_url = urllib.parse.quote_plus(termo_q)
            st.markdown(
                f"Atalhos: [🔍 Google](https://www.google.com/search?q={q_url}) · "
                f"[🏠 ZAP](https://www.google.com/search?q=site:zapimoveis.com.br+{q_url}) · "
                f"[🏡 VivaReal](https://www.google.com/search?q=site:vivareal.com.br+{q_url}) · "
                f"[🟠 OLX](https://www.google.com/search?q=site:olx.com.br+{q_url})"
            )
            txt_an = st.text_area("Cole o texto/link de um anúncio (mesmo sem rua ou terreno):", height=95, key="wiz_an_txt")
            fotos_an = st.file_uploader("Fotos do anúncio (ajuda o Modo Detetive a identificar rua, fachada, padrão e conservação)", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="wiz_an_ft")
            if st.button("🕵️ Investigar Anúncio e Somar à Base", use_container_width=True):
                if not api_key:
                    st.warning("Informe sua Chave API Gemini na barra lateral.")
                elif not txt_an.strip():
                    st.warning("Cole o texto ou link do anúncio.")
                else:
                    with st.status("🕵️ Modo Detetive investigando anúncio (fotos + descrição + Google Maps/Web)...", expanded=True) as st_an:
                        st.write("🔎 Cruzando texto, fotos e portais para descobrir rua, número, terreno e escalas CAIXA...")
                        ft_list = [(f.read(), f.type) for f in (fotos_an or [])]
                        dado = modo_detetive_anuncio(
                            api_key=api_key,
                            texto_anuncio=txt_an,
                            fotos_bytes=ft_list,
                            cidade=cidade_atual,
                            bairro=bairro_atual,
                            tipologia=tip_atual,
                        )
                        nova_linha = padronizar_para_planilha_mae(
                            pd.DataFrame([dado]),
                            cidade_default=cidade_atual,
                            tipologia_default=tip_atual,
                            origem_default="Anúncio (Modo Detetive)",
                        )
                        st_an.update(label="✅ Anúncio investigado e somado à base!", state="complete", expanded=False)
                    # Integra somando sem rodar o detetive em lote novamente (já rodou acima)
                    prev_auto = st.session_state.get("modo_detetive_auto", True)
                    st.session_state["modo_detetive_auto"] = False
                    _integrar_dados_importados(nova_linha, "➕ Somar à base ativa", "Anúncio (Modo Detetive)", salvar_no_drive=True)
                    st.session_state["modo_detetive_auto"] = prev_auto
                    st.rerun()

    with col_acao2:
        with st.expander("🕵️ Modo Detetive & Completar Lacunas (Web / Maps / Street View)", expanded=True):
            st.session_state["modo_detetive_auto"] = st.toggle(
                "🕵️ Ativar Modo Detetive automaticamente ao importar dados",
                value=bool(st.session_state.get("modo_detetive_auto", True)),
                help="Quando ligado, ao subir Excel, colar do SisReN ou importar laudos, o robô já investiga lacunas via Web/Maps e estima terrenos pelo padrão regional.",
            )
            st.download_button(
                "📥 Baixar Modelo Vazio da Planilha-Mãe Padrão (50 colunas)",
                data=gerar_template_planilha_mae_bytes(),
                file_name="Planilha_Mae_Padrao_AvaliaPro.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            if st.session_state["df_pesquisa"] is None:
                st.info("Carregue uma base acima ou conecte o Drive: o Modo Detetive preenche lacunas do SisReN/Excel cruzando anúncios, Google Maps e padrão regional.")
            else:
                df_atual = padronizar_para_planilha_mae(
                    st.session_state["df_pesquisa"],
                    cidade_default=cidade_atual,
                    tipologia_default=tip_atual,
                )
                st.session_state["df_pesquisa"] = df_atual

                faltantes_dict = {}
                for c in COLUNAS_PLANILHA_MAE_PADRAO:
                    if c == "Rastreio_Detetive":
                        continue
                    if c in COLUNAS_TEXTO_MAE:
                        n_v = int(df_atual[c].astype(str).str.strip().isin(["", "nan", "None"]).sum())
                    else:
                        n_v = int(pd.to_numeric(df_atual[c], errors="coerce").isna().sum())
                    if n_v > 0:
                        faltantes_dict[c] = n_v

                if faltantes_dict:
                    resumo_falt = ", ".join([f"**{k}** ({v})" for k, v in list(faltantes_dict.items())[:10]])
                    extra_cnt = f" e +{len(faltantes_dict) - 10} colunas" if len(faltantes_dict) > 10 else ""
                    st.caption(f"🔎 Lacunas na base atual: {resumo_falt}{extra_cnt}.")
                else:
                    st.success("Todas as colunas da Planilha-Mãe Padrão estão preenchidas!")

                grupos_web = st.multiselect(
                    "Grupos para investigar no Modo Detetive (sob demanda):",
                    options=[
                        "Endereço, Localização & Geo (Rua/Nº, CEP, Lat/Lon, Setor Urbano, Renda IBGE)",
                        "Dimensões & Terreno (Áreas, Terreno padrão regional, Testada, Topografia, Esquina)",
                        "Qualidade & Conforto (Padrão, Conservação, Idade, Elevador, Dorms, Vagas, Lazer, Varanda)",
                        "Custos & Mercado (Condomínio, IPTU, Oferta/Transação)",
                    ],
                    default=[
                        "Endereço, Localização & Geo (Rua/Nº, CEP, Lat/Lon, Setor Urbano, Renda IBGE)",
                        "Dimensões & Terreno (Áreas, Terreno padrão regional, Testada, Topografia, Esquina)",
                        "Qualidade & Conforto (Padrão, Conservação, Idade, Elevador, Dorms, Vagas, Lazer, Varanda)",
                    ],
                    key="wiz_grupos_web",
                )
                max_am_web = st.slider("Máximo de amostras para investigar agora:", min_value=5, max_value=50, value=min(15, max(5, len(df_atual))), step=5, key="wiz_max_web")

                if st.button("🕵️ Rodar Modo Detetive na Base Inteira Agora", type="primary", use_container_width=True):
                    if not api_key:
                        st.warning("Informe sua Chave API Gemini na barra lateral esquerda.")
                    else:
                        mapa_grupos = {
                            "Endereço, Localização & Geo (Rua/Nº, CEP, Lat/Lon, Setor Urbano, Renda IBGE)": [
                                "Endereço", "CEP", "Latitude", "Longitude", "Setor Urbano",
                                "Renda Censitária (IBGE)", "Localização / Vocação", "Infraestrutura Urbana",
                            ],
                            "Dimensões & Terreno (Áreas, Terreno padrão regional, Testada, Topografia, Esquina)": [
                                "Área Privativa (m²)", "Área Total (m²)", "Área Terreno (m²)",
                                "Testada / Frente (m)", "Topografia", "Situação na Quadra",
                            ],
                            "Qualidade & Conforto (Padrão, Conservação, Idade, Elevador, Dorms, Vagas, Lazer, Varanda)": [
                                "Padrão de Acabamento", "Estado de Conservação", "Idade Aparente",
                                "Nº de Pavimentos", "Andar", "Elevador", "Dormitórios", "Suítes",
                                "Banheiros", "Total Geral de Vagas", "Vagas Cobertas", "Varanda",
                                "Infra Lazer", "Piscina / Área Gourmet", "Posição Solar / Vista",
                            ],
                            "Custos & Mercado (Condomínio, IPTU, Oferta/Transação)": [
                                "Condomínio (R$/mês)", "IPTU Anual (R$)", "Oferta/Transação",
                            ],
                        }
                        cols_alvo_web = []
                        for g in grupos_web:
                            cols_alvo_web.extend(mapa_grupos.get(g, []))

                        df_enr, stats_d = _executar_detetive_com_status(
                            df_atual,
                            max_rows=max_am_web,
                            cols_alvo=cols_alvo_web,
                            contexto_titulo="Modo Detetive (Base Completa)",
                        )
                        st.session_state["df_pesquisa"] = df_enr
                        srv_w, _ = obter_servico_drive()
                        if srv_w is not None and (stats_d["celulas_web"] > 0 or stats_d["terrenos_base"] > 0):
                            try:
                                nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(
                                    srv_w, cidade_atual or "Geral", tip_atual, df_enr, origem_tag="Modo Detetive", regiao=regiao_atual, bairro=bairro_atual
                                )
                                st.session_state["ultimo_log_detetive"]["drive_msg"] = f"Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} no Drive (**{tot_m}** amostras)."
                            except Exception:
                                pass
                        st.rerun()

                with st.expander("🗺️ Cruzamento Geográfico Local (KML IBGE, PGV, Polo)", expanded=False):
                    n_sem_coord = int(
                        pd.to_numeric(df_atual.get("Latitude"), errors="coerce").isna().sum()
                        if "Latitude" in df_atual.columns
                        else len(df_atual)
                    )
                    if n_sem_coord > 0:
                        st.caption(
                            f"📍 **{n_sem_coord} de {len(df_atual)} amostras** ainda estão sem Latitude/Longitude. "
                            "Com a opção abaixo ligada, o robô **busca as coordenadas automaticamente pelo endereço** (OpenStreetMap gratuito) "
                            "e já cruza com o KML do IBGE em 1 clique — sem precisar usar o Modo Detetive nem pagar API!"
                        )
                    auto_geo_kml = st.checkbox(
                        "📍 Buscar Latitude e Longitude automaticamente pelo endereço (gratuito — p/ linhas sem coordenadas)",
                        value=True,
                        key="wiz_auto_geo_kml",
                    )
                    arq_kml = st.file_uploader("KML do IBGE da cidade (.kml — opcional)", type=["kml"], key="wiz_kml")
                    arq_pgv = st.file_uploader("Planilha PGV Municipal (.xlsx — opcional)", type=["xlsx"], key="wiz_pgv")
                    cp1, cp2 = st.columns(2)
                    polo_lat = cp1.number_input("Latitude Polo (opcional)", value=-19.932000, format="%.6f", key="wiz_plat")
                    polo_lon = cp2.number_input("Longitude Polo (opcional)", value=-43.938000, format="%.6f", key="wiz_plon")

                    if st.button("⚡ Geocodificar Endereços e Enriquecer com KML / PGV / Polo", type="primary", use_container_width=True):
                        df_e = df_atual.copy()
                        setores = None
                        bbox_kml = None
                        fmt_kml = ""
                        if arq_kml:
                            setores, fmt_kml = carregar_kml_ibge(arq_kml)
                            bbox_kml = _calcular_bbox_kml(setores)
                        df_pgv = carregar_pgv_rio(arq_pgv) if arq_pgv else None

                        prog_geo = st.progress(0.0)
                        cache_geo = {}
                        n_geo_rua = 0
                        n_geo_bai = 0
                        n_renda_ok = 0
                        total_rows_g = max(1, len(df_e))

                        with st.status("🗺️ Geocodificando endereços e cruzando com o KML do IBGE...", expanded=True) as st_geo:
                            if setores:
                                st.write(f"📂 KML carregado: **{len(setores)} setores censitários** ({fmt_kml}).")
                            lats_out, lons_out, rendas, pgvs, dists = [], [], [], [], []
                            for pos_r, (idx_r, row) in enumerate(df_e.iterrows()):
                                lat = pd.to_numeric(row.get("Latitude"), errors="coerce")
                                lon = pd.to_numeric(row.get("Longitude"), errors="coerce")

                                if (pd.isna(lat) or pd.isna(lon)) and auto_geo_kml:
                                    g_lat, g_lon, g_prec = geocodificar_endereco_gratuito(
                                        endereco=row.get("Endereço", ""),
                                        bairro=row.get("Bairro", ""),
                                        cidade=row.get("Cidade", "") or cidade_atual,
                                        uf=row.get("UF", ""),
                                        bbox_kml=bbox_kml,
                                        cache_geo=cache_geo,
                                    )
                                    if g_lat is not None and g_lon is not None:
                                        lat, lon = g_lat, g_lon
                                        if g_prec in ("Exata/Rua", "Rua"):
                                            n_geo_rua += 1
                                        else:
                                            n_geo_bai += 1
                                        if "Rastreio_Detetive" in df_e.columns:
                                            df_e.at[idx_r, "Rastreio_Detetive"] = _append_rastreio(
                                                df_e.at[idx_r, "Rastreio_Detetive"], f"Geo OSM ({g_prec})"
                                            )

                                lats_out.append(lat)
                                lons_out.append(lon)

                                if setores and pd.notna(lat) and pd.notna(lon):
                                    s_hit = consultar_ponto_kml(float(lat), float(lon), setores)
                                    if s_hit and s_hit.get("renda_media") is not None:
                                        rendas.append(s_hit["renda_media"])
                                        n_renda_ok += 1
                                    else:
                                        rendas.append(row.get("Renda Censitária (IBGE)"))
                                else:
                                    rendas.append(row.get("Renda Censitária (IBGE)"))

                                if df_pgv is not None and str(row.get("Endereço", "")).strip():
                                    p_hit = consultar_pgv(df_pgv, str(row.get("Endereço", "")), str(row.get("Bairro", "")))
                                    pgvs.append(p_hit["valor"] if p_hit else row.get("PGV Prefeitura"))
                                else:
                                    pgvs.append(row.get("PGV Prefeitura"))

                                if pd.notna(lat) and pd.notna(lon):
                                    dists.append(distancia_haversine_m(float(lat), float(lon), polo_lat, polo_lon))
                                else:
                                    dists.append(row.get("Distância ao Polo (m)"))

                                prog_geo.progress((pos_r + 1) / total_rows_g)

                            df_e["Latitude"] = lats_out
                            df_e["Longitude"] = lons_out
                            if setores:
                                df_e["Renda Censitária (IBGE)"] = rendas
                            if df_pgv is not None:
                                df_e["PGV Prefeitura"] = pgvs
                            df_e["Distância ao Polo (m)"] = dists

                            # Geocodifica também o Imóvel Avaliando para já preencher a Renda IBGE dele na Etapa 4!
                            renda_av_msg = ""
                            if setores and (meta.get("endereco") or meta.get("bairro")):
                                av_lat, av_lon, av_prec = geocodificar_endereco_gratuito(
                                    endereco=meta.get("endereco", ""),
                                    bairro=meta.get("bairro", ""),
                                    cidade=cidade_atual,
                                    bbox_kml=bbox_kml,
                                    cache_geo=cache_geo,
                                )
                                if av_lat is not None and av_lon is not None:
                                    s_av = consultar_ponto_kml(float(av_lat), float(av_lon), setores)
                                    if s_av and s_av.get("renda_media") is not None:
                                        meta["renda_ibge_kml"] = round(float(s_av["renda_media"]), 2)
                                        renda_av_msg = f"Avaliando localizado ({av_prec}) → Renda IBGE = **{fmt_moeda_ptbr(meta['renda_ibge_kml'])}**"

                            st_geo.update(
                                label=(
                                    f"✅ Concluído: +{n_geo_rua + n_geo_bai} coordenadas encontradas "
                                    + (f"· {n_renda_ok}/{len(df_e)} rendas IBGE preenchidas pelo KML" if setores else "")
                                ),
                                state="complete",
                                expanded=False,
                            )

                        st.session_state["df_pesquisa"] = padronizar_para_planilha_mae(df_e)
                        st.session_state["ultimo_log_kml"] = {
                            "n_total": len(df_e),
                            "geo_rua": n_geo_rua,
                            "geo_bai": n_geo_bai,
                            "tem_kml": bool(setores),
                            "n_setores": len(setores) if setores else 0,
                            "renda_ok": n_renda_ok,
                            "renda_av_msg": renda_av_msg,
                        }
                        st.rerun()

    # ==================================================================
    # PAINÉIS PERSISTENTES DE RESULTADO (IMPORTAÇÃO, LOTE PDF, WEB, DETETIVE)
    # ==================================================================
    if st.session_state.get("ultimo_log_importacao"):
        st.info(st.session_state["ultimo_log_importacao"])

    log_kml = st.session_state.get("ultimo_log_kml")
    if log_kml:
        st.success(
            f"🗺️ **Geocodificação & Cruzamento KML concluídos:** "
            f"**+{log_kml['geo_rua'] + log_kml['geo_bai']} coordenadas** "
            f"({log_kml['geo_rua']} por rua/endereço · {log_kml['geo_bai']} por bairro)"
            + (f" · **{log_kml['renda_ok']}/{log_kml['n_total']} rendas IBGE** preenchidas pelo KML ({log_kml['n_setores']} setores)" if log_kml["tem_kml"] else "")
            + (f"  \n🎯 {log_kml['renda_av_msg']}" if log_kml.get("renda_av_msg") else "")
        )

    log_pdf = st.session_state.get("ultimo_log_lote_pdfs")
    if log_pdf:
        with st.expander(
            f"📂 Triagem do Lote de Laudos PDF: {log_pdf['compativeis']} no cálculo atual · {log_pdf['outros']} de outras cidades/tipologias",
            expanded=True,
        ):
            if log_pdf["arquivados_drv"] > 0:
                st.caption(f"☁️ {log_pdf['arquivados_drv']} laudo(s) de outras cidades/tipologias arquivado(s) automaticamente nas pastas corretas do Drive.")
            st.dataframe(pd.DataFrame(log_pdf["tabela"]), use_container_width=True, hide_index=True)

    log_det = st.session_state.get("ultimo_log_detetive")
    if log_det:
        st.success(f"🕵️ **Relatório do Modo Detetive:** {log_det['msg']}")
        md1, md2, md3, md4 = st.columns(4)
        md1.metric("Amostras Investigadas", log_det["amostras_analisadas"])
        md2.metric("Células Web / Maps", f"+{log_det['celulas_web']}")
        md3.metric("Terrenos (Padrão Base)", f"+{log_det['terrenos_base']}")
        md4.metric("Endereços Descobertos", f"+{log_det['enderecos_descobertos']}")
        if log_det.get("drive_msg"):
            st.caption(f"☁️ {log_det['drive_msg']}")

    log_b = st.session_state.get("ultimo_log_busca_web")
    if log_b:
        if log_b["integrados"] > 0:
            st.success(
                f"🌐 **Busca na internet concluída ({log_b['local']}):** "
                f"**+{log_b['integrados']} dado(s) novo(s) integraram a base!** "
                f"(Total na base agora: **{log_b['total_base']}** amostras)"
            )
        else:
            st.info(
                f"🌐 **Busca na internet concluída ({log_b['local']}):** "
                f"{log_b['encontrados']} imóvel(is) encontrado(s), **0 novos** integrados "
                f"({log_b['duplicados']} já existia(m) na base)."
            )
        mb1, mb2, mb3, mb4 = st.columns(4)
        mb1.metric("Encontrados na Web", log_b["encontrados"])
        mb2.metric("Novos Integrados", f"+{log_b['integrados']}")
        mb3.metric("Já Existiam (Ignorados)", log_b["duplicados"])
        mb4.metric("Total Atual na Base", log_b["total_base"])
        if log_b.get("drive_msg"):
            st.caption(f"☁️ {log_b['drive_msg']}")
        if log_b.get("fontes"):
            with st.expander(f"🔗 Fontes consultadas na busca web ({len(log_b['fontes'])} links)", expanded=False):
                for fw in log_b["fontes"]:
                    st.markdown(f"- [{fw['titulo']}]({fw['url']})")

    # ==================================================================
    # GESTOR DE SETOR URBANO POR BAIRRO (ESCALA OFICIAL 1–5 + IA)
    # ==================================================================
    if st.session_state["df_pesquisa"] is not None:
        st.divider()
        incons_setor = detectar_inconsistencias_setor_bairro(st.session_state["df_pesquisa"])
        exp_setor_open = bool(incons_setor) or bool(st.session_state.get("ultimo_log_setor_bairro"))
        titulo_setor = (
            f"🗺️ Setor Urbano por Bairro — ⚠️ {len(incons_setor)} bairro(s) com setores divergentes na base!"
            if incons_setor
            else "🗺️ Setor Urbano por Bairro (Escala Oficial 1–5 • 1 setor único por bairro)"
        )
        with st.expander(titulo_setor, expanded=exp_setor_open):
            if incons_setor:
                st.warning(
                    "⚠️ **Variação de Setor Urbano detectada dentro do mesmo bairro:** "
                    + " · ".join(incons_setor)
                    + ". Clique abaixo para o robô analisar e unificar toda a planilha (inclusive os dados já existentes) pela escala oficial 1–5."
                )
            else:
                st.caption(
                    "Escala oficial: **5** Alto · **4** Médio-Alto · **3** Médio · **2** Médio-Baixo · **1** Baixo. "
                    "Bairros já cadastrados aplicam a nota oficial; bairros novos são classificados pela IA com 1 único setor por bairro."
                )

            cs_b1, cs_b2, cs_b3 = st.columns([1.8, 1.5, 1.3])
            if cs_b1.button(
                "🤖 Analisar e Ajustar Setor Urbano em Toda a Planilha (Inclusive Existentes)",
                type="primary",
                use_container_width=True,
                key="e3_btn_padronizar_setor_all",
            ):
                with st.spinner("Padronizando Setor Urbano por bairro (Tabela Oficial + IA para bairros novos)..."):
                    df_aj_s, tab_s_new, res_s_all = padronizar_setor_urbano_por_bairro(
                        st.session_state["df_pesquisa"],
                        st.session_state.get("tabela_setor_urbano_df"),
                        cidade_padrao=cidade_atual,
                        api_key=api_key,
                        usar_ia_novos=bool(api_key),
                        sobrescrever_existentes=True,
                    )
                    st.session_state["df_pesquisa"] = df_aj_s
                    st.session_state["tabela_setor_urbano_df"] = tab_s_new
                    st.session_state["ultimo_log_setor_bairro"] = res_s_all
                    if service_drv is not None:
                        drive_salvar_tabela_setor(service_drv, tab_s_new)
                        if not st.session_state.get("base_mesclada_cidades") and cidade_atual:
                            try:
                                drive_alimentar_planilha_mae(
                                    service_drv, cidade_atual, tip_atual, df_aj_s,
                                    origem_tag="Ajuste Setor Urbano", regiao=regiao_atual, bairro=bairro_atual
                                )
                            except Exception:
                                pass
                st.rerun()

            up_tab_setor = cs_b2.file_uploader(
                "Importar/Atualizar Excel de Setor Urbano (.xlsx)",
                type=["xlsx"],
                key="e3_up_tab_setor",
                label_visibility="collapsed",
            )
            if up_tab_setor is not None and cs_b3.button("📥 Carregar Excel de Setores", use_container_width=True, key="e3_btn_load_tab_setor"):
                df_imp_set = importar_excel_setor_urbano(up_tab_setor)
                if len(df_imp_set) > 0:
                    tab_merged = _mesclar_tabelas_setor(st.session_state.get("tabela_setor_urbano_df"), df_imp_set)
                    st.session_state["tabela_setor_urbano_df"] = tab_merged
                    if service_drv is not None:
                        drive_salvar_tabela_setor(service_drv, tab_merged)
                    st.success(f"✅ {len(df_imp_set)} bairros importados na tabela oficial de Setor Urbano!")
                    st.rerun()
                else:
                    st.warning("Não encontrei colunas de Setor e Bairros nesta planilha.")

            log_sb = st.session_state.get("ultimo_log_setor_bairro")
            if log_sb and log_sb.get("bairros_resumo"):
                st.success(
                    f"✅ **Setor Urbano padronizado por bairro:** **{log_sb['ajustados']} linha(s)** ajustada(s) "
                    f"({log_sb['bairros_tabela']} bairro(s) da tabela oficial · {log_sb['bairros_ia']} classificado(s) pela IA)."
                )
                st.dataframe(pd.DataFrame(log_sb["bairros_resumo"]), use_container_width=True, hide_index=True)

            with st.expander("📝 Editar / Ver Tabela Salva de Setor Urbano por Bairro", expanded=False):
                st.caption("Qualquer alteração aqui fica salva no app (e no Google Drive `AvaliaPro_Bases/Tabela_Setor_Urbano_Bairros.xlsx`).")
                tab_cur = st.session_state.get("tabela_setor_urbano_df")
                if tab_cur is None or len(tab_cur) == 0:
                    tab_cur = obter_tabela_setor_padrao_df()
                tab_ed = st.data_editor(
                    tab_cur,
                    num_rows="dynamic",
                    use_container_width=True,
                    key="e3_editor_tabela_setor",
                )
                if st.button("💾 Salvar Tabela de Setores e Reaplicar na Base", key="e3_btn_save_tab_setor"):
                    tab_limpa = _mesclar_tabelas_setor(tab_ed, pd.DataFrame())
                    st.session_state["tabela_setor_urbano_df"] = tab_limpa
                    df_reap, tab_limpa, res_reap = padronizar_setor_urbano_por_bairro(
                        st.session_state["df_pesquisa"],
                        tab_limpa,
                        cidade_padrao=cidade_atual,
                        api_key="",
                        usar_ia_novos=False,
                        sobrescrever_existentes=True,
                    )
                    st.session_state["df_pesquisa"] = df_reap
                    st.session_state["ultimo_log_setor_bairro"] = res_reap
                    if service_drv is not None:
                        ok_s, msg_s = drive_salvar_tabela_setor(service_drv, tab_limpa)
                        if ok_s:
                            st.success(msg_s)
                    st.rerun()

    # ==================================================================
    # GESTOR DE ESTADO DE CONSERVAÇÃO (ESCALA OFICIAL 1–6 CAIXA + MICRONUMEROSIDADE)
    # ==================================================================
    if st.session_state["df_pesquisa"] is not None:
        diag_cons_e3 = diagnosticar_escala_conservacao(st.session_state["df_pesquisa"])
        if diag_cons_e3["tem_coluna"]:
            alerta_cons = (
                diag_cons_e3["escala_suspeita_1_4"]
                or (not diag_cons_e3["micro_ok"])
                or diag_cons_e3["n_vazios"] > 0
            )
            exp_cons_open = (
                diag_cons_e3["escala_suspeita_1_4"]
                or (not diag_cons_e3["micro_ok"])
                or bool(st.session_state.get("ultimo_log_conservacao"))
            )
            if diag_cons_e3["escala_suspeita_1_4"]:
                tit_cons = "🔧 Estado de Conservação — 🚨 Escala fora do padrão (1–4) detectada na base!"
            elif not diag_cons_e3["micro_ok"]:
                tit_cons = f"🔧 Estado de Conservação — ⚠️ Violação de micronumerosidade ({len(diag_cons_e3['niveis_violados'])} nível(is) isolado(s))!"
            else:
                tit_cons = "🔧 Estado de Conservação (Escala Oficial 1–6 CAIXA • Micronumerosidade OK)"

            with st.expander(tit_cons, expanded=exp_cons_open):
                if diag_cons_e3["escala_suspeita_1_4"]:
                    st.error(f"🚨 {diag_cons_e3['motivo_escala']}")
                if not diag_cons_e3["micro_ok"]:
                    viol_txt_c = " · ".join([f"Nota **{nv}**: apenas **{q}** dado(s)" for nv, q in diag_cons_e3["niveis_violados"]])
                    st.warning(
                        f"⚠️ **Micronumerosidade por nível (ABNT NBR 14.653-2, Anexo A, item A.2.1):** "
                        f"{viol_txt_c} (mínimo normativo para esta base: **{diag_cons_e3['min_nbr']}** dados por nível)."
                    )
                if diag_cons_e3["n_vazios"] > 0:
                    st.info(f"ℹ️ Há **{diag_cons_e3['n_vazios']} amostra(s)** com `Estado de Conservação` vazio.")

                if diag_cons_e3["tabela_freq"]:
                    st.dataframe(pd.DataFrame(diag_cons_e3["tabela_freq"]), use_container_width=True, hide_index=True)

                st.markdown("**1. Conversão de Escala Antiga (`1` Pequenos Reparos, `2` Regular, `3` Bom, `4` Novo → Padrão CAIXA `1–6`):**")
                mc1, mc2, mc3, mc4 = st.columns(4)
                map_c1 = mc1.number_input("1 (Peq. Reparos) →", min_value=1, max_value=6, value=3, step=1, key="e3_map_c1")
                map_c2 = mc2.number_input("2 (Regular) →", min_value=1, max_value=6, value=4, step=1, key="e3_map_c2")
                map_c3 = mc3.number_input("3 (Bom) →", min_value=1, max_value=6, value=5, step=1, key="e3_map_c3")
                map_c4 = mc4.number_input("4 (Novo) →", min_value=1, max_value=6, value=6, step=1, key="e3_map_c4")
                mapa_1_4_ui = {1: int(map_c1), 2: int(map_c2), 3: int(map_c3), 4: int(map_c4)}

                c_op_c1, c_op_c2 = st.columns([1.4, 1.4])
                acao_iso_lbl = c_op_c1.selectbox(
                    "Se sobrar nível isolado fora da micronumerosidade (ex.: 1 único dado nota 6):",
                    options=[
                        "🔄 Reagrupar nível isolado para o nível vizinho (ex.: 6 → 5)",
                        "✂️ Desabilitar (*) linhas de níveis isolados",
                        "⏸️ Apenas avisar (não alterar níveis isolados)",
                    ],
                    index=0,
                    key="e3_acao_iso_conserv",
                )
                acao_iso_cod = "reagrupar" if "Reagrupar" in acao_iso_lbl else ("desabilitar" if "Desabilitar" in acao_iso_lbl else "nenhum")
                reest_all_ia = c_op_c2.checkbox(
                    "🤖 Recalibrar TODA a base com IA (além das lacunas) para o padrão 1–6 CAIXA",
                    value=False,
                    key="e3_chk_reest_cons_all",
                )

                bc1, bc2 = st.columns(2)
                if bc1.button(
                    "🔄 Converter 1–4 → 1–6 e Ajustar Micronumerosidade Agora",
                    type="primary" if diag_cons_e3["escala_suspeita_1_4"] else "secondary",
                    use_container_width=True,
                    key="e3_btn_conv_conserv",
                ):
                    df_c_out, log_c = estimar_estado_conservacao_base(
                        st.session_state["df_pesquisa"],
                        api_key="",
                        cidade_padrao=cidade_atual,
                        tipologia_padrao=tip_atual,
                        usar_ia=False,
                        converter_1_4_antes=True,
                        mapa_1_4=mapa_1_4_ui,
                        tratar_niveis_isolados=acao_iso_cod,
                        reestimar_todos_com_ia=False,
                    )
                    # Se o usuário clicou explícito em Converter mesmo quando já havia alguns 5/6, garante a conversão
                    if log_c["convertidos"] == 0 and diag_cons_e3["escala_suspeita_1_4"]:
                        df_c_out, n_cv2 = converter_escala_conservacao_1_4_para_1_6(df_c_out, mapa_conv=mapa_1_4_ui, proteger_origens_1_6=True)
                        log_c["convertidos"] += n_cv2
                    st.session_state["df_pesquisa"] = df_c_out
                    st.session_state["ultimo_log_conservacao"] = log_c["msg"]
                    if service_drv is not None and not st.session_state.get("base_mesclada_cidades") and cidade_atual:
                        try:
                            drive_alimentar_planilha_mae(
                                service_drv, cidade_atual, tip_atual, df_c_out,
                                origem_tag="Ajuste Conservação 1-6", regiao=regiao_atual, bairro=bairro_atual
                            )
                        except Exception:
                            pass
                    st.rerun()

                if bc2.button(
                    "🤖 Estimar / Padronizar Conservação (1–6 CAIXA) com IA + Mercado",
                    type="primary" if (not diag_cons_e3["escala_suspeita_1_4"] and alerta_cons) else "secondary",
                    use_container_width=True,
                    key="e3_btn_est_conserv_ia",
                ):
                    with st.spinner("Padronizando e estimando Estado de Conservação na escala oficial 1–6 CAIXA..."):
                        df_c_out, log_c = estimar_estado_conservacao_base(
                            st.session_state["df_pesquisa"],
                            api_key=api_key,
                            cidade_padrao=cidade_atual,
                            tipologia_padrao=tip_atual,
                            usar_ia=bool(api_key),
                            converter_1_4_antes=True,
                            mapa_1_4=mapa_1_4_ui,
                            tratar_niveis_isolados=acao_iso_cod,
                            reestimar_todos_com_ia=reest_all_ia,
                        )
                    st.session_state["df_pesquisa"] = df_c_out
                    st.session_state["ultimo_log_conservacao"] = log_c["msg"]
                    if service_drv is not None and not st.session_state.get("base_mesclada_cidades") and cidade_atual:
                        try:
                            drive_alimentar_planilha_mae(
                                service_drv, cidade_atual, tip_atual, df_c_out,
                                origem_tag="Conservação IA 1-6", regiao=regiao_atual, bairro=bairro_atual
                            )
                        except Exception:
                            pass
                    st.rerun()

                if st.session_state.get("ultimo_log_conservacao"):
                    st.success(f"✅ {st.session_state['ultimo_log_conservacao']}")

    # ==================================================================
    # PRÉVIA EDITÁVEL DA BASE ATUAL
    # ==================================================================
    if st.session_state["df_pesquisa"] is not None:
        st.divider()
        st.subheader(f"📋 Base Ativa ({len(st.session_state['df_pesquisa'])} amostras) — {st.session_state['origem_pesquisa']}")
        st.caption(
            "Você pode editar qualquer célula diretamente abaixo. A última coluna **`Rastreio_Detetive`** mostra exatamente o que foi inferido/estimado pelo robô."
        )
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
        # Controle explícito dos dados marcados com '*' (Habilitado = False) na base
        df_trab = df_base.copy()
        if "Habilitado" in df_trab.columns:
            hab_mask = _parse_bool_habilitado(df_trab["Habilitado"])
            n_hab_b = int(hab_mask.sum())
            n_des_b = int((~hab_mask).sum())
            if n_des_b > 0:
                modo_ast_e4 = st.radio(
                    f"📌 Sua base tem **{n_hab_b} dados habilitados** e **{n_des_b} desabilitados (`*`)**. Como deseja rodar o cálculo?",
                    [
                        f"🔒 Respeitar os `*` da base (usar apenas os {n_hab_b} habilitados)",
                        f"🔓 Liberar todos os {len(df_trab)} dados para o robô testar habilitar/desabilitar",
                    ],
                    horizontal=True,
                    key="wiz_modo_ast_e4",
                )
                if "Respeitar" in modo_ast_e4:
                    df_trab = df_trab[hab_mask].copy()

        # Filtro opcional de bairros
        col_bairro = next((c for c in df_trab.columns if c.upper() == "BAIRRO"), None)
        if col_bairro:
            bairros_disp = sorted(df_trab[col_bairro].dropna().astype(str).unique().tolist())
            if "wiz_bairros_sel_e4" in st.session_state:
                st.session_state["wiz_bairros_sel_e4"] = [b for b in st.session_state["wiz_bairros_sel_e4"] if b in bairros_disp]
            bairros_sel = st.multiselect(
                "Filtrar Bairros da Pesquisa (deixe vazio para usar todos):",
                options=bairros_disp,
                key="wiz_bairros_sel_e4",
            )
            if bairros_sel:
                df_trab = df_trab[df_trab[col_bairro].astype(str).isin(bairros_sel)].copy()

        # ==============================================================
        # MODO DO SETOR URBANO: POR BAIRRO (SALVOS) VS. POR CIDADE
        # ==============================================================
        col_setor_e4 = next((c for c in df_trab.columns if "SETOR" in c.upper() and "CD_SETOR" not in c.upper()), None)
        cidades_na_base = []
        if "Cidade" in df_trab.columns:
            cidades_na_base = sorted({
                str(x).strip() for x in df_trab["Cidade"].dropna().tolist()
                if str(x).strip() and str(x).strip().lower() not in ("nan", "none")
            })
        cid_av_str = str(meta.get("cidade") or "").strip()
        if cid_av_str and all(_norm_cidade_setor(c) != _norm_cidade_setor(cid_av_str) for c in cidades_na_base):
            cidades_na_base.append(cid_av_str)

        if col_setor_e4 or len(cidades_na_base) >= 2:
            if col_setor_e4 is None:
                col_setor_e4 = "Setor Urbano"
                df_trab[col_setor_e4] = np.nan

            st.markdown("##### 🗺️ Configuração da Variável `Setor Urbano`")
            opcoes_modo_setor = [
                "🏘️ Por Bairro (usar índices 1–5 já salvos por bairro)",
                "🏙️ Por Cidade (cidades pequenas / bases mescladas — ex.: Santana do Paraíso = 1, Ipatinga = 2)",
            ]
            idx_def_setor = 1 if (st.session_state.get("modo_setor_urbano") == "Por Cidade" or (len(cidades_na_base) >= 2 and st.session_state.get("base_mesclada_cidades"))) else 0
            esc_modo_setor = st.radio(
                "Como deseja classificar o `Setor Urbano` neste cálculo?",
                options=opcoes_modo_setor,
                index=idx_def_setor,
                horizontal=True,
                key="wiz_radio_modo_setor",
            )
            if "Por Cidade" in esc_modo_setor:
                st.session_state["modo_setor_urbano"] = "Por Cidade"
                if len(cidades_na_base) == 0:
                    cidades_na_base = [cid_av_str or "Cidade Principal"]
                st.caption("Defina o índice numérico de `Setor Urbano` para cada cidade presente na amostra (ex.: Santana do Paraíso = 1, Ipatinga = 2):")
                mapa_atual_c = dict(st.session_state.get("mapa_setor_cidades") or {})
                cols_cid_ui = st.columns(min(4, max(1, len(cidades_na_base))))
                novo_mapa_c = {}
                for i_c, cid_nm in enumerate(cidades_na_base):
                    def_val_c = float(mapa_atual_c.get(cid_nm, float(i_c + 1)))
                    novo_mapa_c[cid_nm] = cols_cid_ui[i_c % len(cols_cid_ui)].number_input(
                        f"Índice: {cid_nm}",
                        min_value=1.0,
                        max_value=20.0,
                        value=def_val_c,
                        step=1.0,
                        key=f"wiz_setor_cid_{_norm_cidade_setor(cid_nm)}",
                    )
                st.session_state["mapa_setor_cidades"] = novo_mapa_c
                mapa_norm_c = {_norm_cidade_setor(k): float(v) for k, v in novo_mapa_c.items()}
                if "Cidade" in df_trab.columns:
                    df_trab[col_setor_e4] = df_trab["Cidade"].apply(
                        lambda x: mapa_norm_c.get(_norm_cidade_setor(x), np.nan)
                    )
                if len(cidades_na_base) < 2:
                    st.info("ℹ️ Como só há 1 cidade na amostra atual, o índice por cidade será constante (não entrará como variável na regressão). Para comparar 2 cidades, mescle as bases na Etapa 3.")
            else:
                st.session_state["modo_setor_urbano"] = "Por Bairro"
                incons_e4 = detectar_inconsistencias_setor_bairro(df_trab)
                if incons_e4:
                    st.warning(
                        "⚠️ Ainda há bairros com mais de um Setor Urbano nesta base: "
                        + " · ".join(incons_e4)
                        + ". Volte na Etapa 3 e clique em **Analisar e Ajustar Setor Urbano em Toda a Planilha**."
                    )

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

        if len(vars_candidatas) == 0:
            st.error(
                f"🚫 **Nenhuma variável independente numérica válida foi encontrada na base filtrada ({len(df_trab)} linha(s) ativa(s)).**  \n"
                "Para entrar no modelo, uma variável precisa ter pelo menos **3 dados numéricos preenchidos** e **2 valores diferentes**."
            )
            st.info(
                "🔎 **O que costuma causar isso:**  \n"
                "• Filtro de bairro acima deixou menos de 3 imóveis ativos (limpe o filtro de bairros);  \n"
                "• A opção **Respeitar os `*`** deixou menos de 3 dados habilitados (mude para **Liberar todos os dados**);  \n"
                "• As colunas numéricas (Área, Padrão, Conservação, Setor, etc.) ainda estão vazias ou com um único valor igual em todas as linhas."
            )
            if st.button("⬅️ Voltar para Base de Pesquisa (Etapa 3)", type="primary", key="e4_back_no_vars"):
                st.session_state["etapa"] = 3
                st.rerun()
            st.stop()

        # ==============================================================
        # AUTO-SIMULAÇÕES + 🎯 BUSCA DE VALOR (MERCADO OU VALOR ESTIPULADO)
        # ==============================================================
        area_av_e4 = float(meta.get("area_principal") or 100.0)
        ref_local_e4 = estimar_referencia_local_amostra(df_trab, meta, st.session_state.get("av_valores_vars"), col_vu)
        mkt_web_e4 = st.session_state.get("mercado_regional_res")
        tem_web_e4 = bool(mkt_web_e4 and mkt_web_e4.get("sucesso") and float(mkt_web_e4.get("vu_medio") or 0) > 0)

        if tem_web_e4:
            vu_mkt_e4 = float(mkt_web_e4["vu_medio"])
            v_tot_mkt_e4 = float(mkt_web_e4.get("valor_total_medio") or (vu_mkt_e4 * area_av_e4))
            fonte_mkt_e4 = "Pesquisa Web (Imóveis Assemelhados)"
        elif ref_local_e4 and float(ref_local_e4.get("vu_medio") or 0) > 0:
            vu_mkt_e4 = float(ref_local_e4["vu_medio"])
            v_tot_mkt_e4 = float(ref_local_e4.get("valor_total_medio") or (vu_mkt_e4 * area_av_e4))
            fonte_mkt_e4 = ref_local_e4["fonte"]
        else:
            vu_mkt_e4 = 0.0
            v_tot_mkt_e4 = 0.0
            fonte_mkt_e4 = "Sem referência"

        with st.expander("🤖 Auto-Simulações Inteligentes & 🎯 Busca de Valor (ABNT NBR 14.653-2)", expanded=True):
            st.caption(
                "O robô seleciona e testa automaticamente combinações das variáveis disponíveis, transformações SisReN e dados habilitados/desabilitados "
                "para encontrar o melhor modelo **dentro das normas ABNT NBR 14.653-2** (evitando oscilações bruscas de valor) mais próximo do valor de mercado ou do valor que você estipular."
            )

            # --- Painel de Escolha do Alvo da Busca de Valor ---
            opcoes_busca = [
                "🏘️ Buscar Valor de Mercado (Pesquisa Web + Base Local)",
                "🎯 Buscar Valor Estipulado por Mim",
                "📊 Apenas Melhor Ajuste Estatístico (R² / Grau III)",
            ]
            idx_bv_def = 0 if st.session_state.get("modo_busca_valor") == "mercado" else (1 if st.session_state.get("modo_busca_valor") == "estipulado" else 2)
            esc_busca = st.radio(
                "🎯 Objetivo da Busca de Valor:",
                options=opcoes_busca,
                index=idx_bv_def,
                horizontal=True,
                key="wiz_radio_busca_valor",
            )

            vu_alvo_efetivo = None
            v_tot_alvo_efetivo = 0.0
            modo_busca_ativo = False
            rotulo_alvo = ""

            if "Valor de Mercado" in esc_busca:
                st.session_state["modo_busca_valor"] = "mercado"
                modo_busca_ativo = True
                vu_alvo_efetivo = vu_mkt_e4 if vu_mkt_e4 > 0 else None
                v_tot_alvo_efetivo = v_tot_mkt_e4
                rotulo_alvo = fonte_mkt_e4

                cm1, cm2 = st.columns([2.3, 1.3])
                if v_tot_mkt_e4 > 0:
                    cm1.info(
                        f"📌 **Valor de Mercado de Referência ({fonte_mkt_e4}):** "
                        f"**{fmt_moeda_ptbr(v_tot_mkt_e4)}** ({fmt_moeda_ptbr(vu_mkt_e4)}/m² para {area_av_e4:.2f} m²)"
                    )
                else:
                    cm1.warning("Ainda sem referência de mercado calculada — clique ao lado para consultar a web.")

                lbl_btn_web_e4 = "🔄 Atualizar Mercado Web" if tem_web_e4 else "🌐 Consultar Mercado Regional (Web)"
                if cm2.button(lbl_btn_web_e4, use_container_width=True, key="e4_btn_consultar_mkt_web"):
                    if not api_key:
                        st.warning("Informe sua Chave API Gemini na barra lateral (ou conecte o Drive da empresa) para consultar imóveis assemelhados na web.")
                    elif not str(meta.get("cidade") or "").strip():
                        st.warning("Informe a **Cidade** na Etapa 2 para consultar o mercado regional na web.")
                    else:
                        with st.status("🌐 Consultando imóveis assemelhados na região para definir o Valor de Mercado...", expanded=False) as st_m4:
                            try:
                                res_m4 = estimar_valor_mercado_regional_web(
                                    api_key=api_key,
                                    meta=meta,
                                    av_valores=st.session_state.get("av_valores_vars"),
                                )
                                st.session_state["mercado_regional_res"] = res_m4
                                st.session_state["mercado_regional_chave"] = (
                                    f"{meta.get('cidade')}|{meta.get('bairro')}|{meta.get('tipologia')}|{round(area_av_e4, 1)}"
                                )
                                st_m4.update(label="✅ Valor de mercado regional atualizado!", state="complete", expanded=False)
                                st.rerun()
                            except Exception as exc_m4:
                                st_m4.update(label=f"⚠️ Falha na consulta web ({exc_m4}) — mantendo referência local.", state="error", expanded=True)

            elif "Estipulado" in esc_busca:
                st.session_state["modo_busca_valor"] = "estipulado"
                modo_busca_ativo = True
                rotulo_alvo = "Valor Estipulado"

                ce1, ce2 = st.columns([1.8, 1.8])
                val_est_init = st.session_state.get("valor_estipulado_txt", "")
                if not val_est_init:
                    sug_est_tot = float(meta.get("valor_compra_venda") or 0.0) or v_tot_mkt_e4
                    if sug_est_tot > 0:
                        val_est_init = fmt_moeda_ptbr(sug_est_tot).replace("R$ ", "")
                val_est_txt = ce1.text_input(
                    "💰 Valor Total que o robô deve buscar (R$):",
                    value=val_est_init,
                    placeholder="Ex.: 480.000,00",
                    key="e4_input_val_estipulado",
                )
                st.session_state["valor_estipulado_txt"] = val_est_txt
                v_est_num, est_ok = parse_moeda_ptbr(val_est_txt)
                st.session_state["valor_estipulado_num"] = v_est_num
                if est_ok and v_est_num > 0 and area_av_e4 > 0:
                    vu_alvo_efetivo = round(v_est_num / area_av_e4, 2)
                    v_tot_alvo_efetivo = v_est_num
                    ce2.info(
                        f"🎯 **Alvo definido:** **{fmt_moeda_ptbr(v_est_num)}**  \n"
                        f"Equivalente unitário: **{fmt_moeda_ptbr(vu_alvo_efetivo)}/m²** ({area_av_e4:.2f} m²)"
                    )
                else:
                    ce2.warning("Digite um valor total válido (ex.: `480.000,00`). Enquanto vazio, usa a referência local.")
                    vu_alvo_efetivo = vu_mkt_e4 if vu_mkt_e4 > 0 else None
                    v_tot_alvo_efetivo = v_tot_mkt_e4
            else:
                st.session_state["modo_busca_valor"] = "estatistico"
                modo_busca_ativo = False
                vu_alvo_efetivo = vu_mkt_e4 if vu_mkt_e4 > 0 else None
                v_tot_alvo_efetivo = v_tot_mkt_e4
                rotulo_alvo = "Referência Anti-Oscilação"

            # --- Controles da Auto-Simulação ---
            oa1, oa2, oa3, oa4 = st.columns([1.8, 1.3, 0.9, 0.9])
            if "wiz_auto_obrig" in st.session_state:
                st.session_state["wiz_auto_obrig"] = [v for v in st.session_state["wiz_auto_obrig"] if v in vars_candidatas]
            vars_obrig_sel = oa1.multiselect(
                "Variáveis obrigatórias (opcional):",
                options=vars_candidatas,
                key="wiz_auto_obrig",
                help="Se quiser forçar que alguma variável (ex.: Área Total) entre em todas as simulações.",
            )
            meta_sig_lbl = oa2.selectbox(
                "Meta de Significância NBR:",
                options=["Grau III (≤ 9,9%)", "Grau II (≤ 20%)", "Grau I (≤ 29,9%)"],
                index=0,
                key="wiz_meta_sig_nbr",
                help="Modelos com significância > 29,9% (fora da NBR 14.653-2) são automaticamente rejeitados.",
            )
            sig_limite_sel = 9.9 if "9,9%" in meta_sig_lbl else (20.0 if "20%" in meta_sig_lbl else 29.9)

            max_lim_vars = min(7, max(1, len(vars_candidatas)))
            val_min_def = max(1, min(2, max_lim_vars))
            if "wiz_auto_minv" in st.session_state:
                st.session_state["wiz_auto_minv"] = max(1, min(int(st.session_state["wiz_auto_minv"]), max_lim_vars))
            min_v_auto = oa3.number_input(
                "Mín. vars",
                min_value=1,
                max_value=max_lim_vars,
                value=val_min_def,
                step=1,
                key="wiz_auto_minv",
            )

            min_para_max = int(min_v_auto)
            val_max_def = max(min_para_max, min(5, max_lim_vars))
            if "wiz_auto_maxv" in st.session_state:
                st.session_state["wiz_auto_maxv"] = max(min_para_max, min(int(st.session_state["wiz_auto_maxv"]), max_lim_vars))
            max_v_auto = oa4.number_input(
                "Máx. vars",
                min_value=min_para_max,
                max_value=max_lim_vars,
                value=val_max_def,
                step=1,
                key="wiz_auto_maxv",
            )

            eh_casa_av = str(meta.get("tipologia", "")).strip().lower() == "casa"
            ob1, ob2, ob3, ob4 = st.columns([1.3, 1.2, 1.0, 0.9])
            exigir_terreno_auto = ob1.checkbox(
                "🏡 Exigir variável de terreno (Área Terreno OU Relação T/C)",
                value=eh_casa_av,
                key="wiz_auto_terreno",
                help="Para Casas (padrão CAIXA), garante que todas as simulações incluam Área Terreno ou Relação Terreno/Construção.",
            )
            desab_dados_auto = ob2.checkbox(
                "🎯 Habilitar/desabilitar dados via DFBETA/Resíduo (p/ enquadrar na NBR)",
                value=True,
                key="wiz_auto_out",
            )
            max_desab_auto = ob3.slider(
                "Máx. dados p/ desabilitar:",
                min_value=1,
                max_value=20,
                value=min(14, max(4, int(len(df_trab) * 0.30))),
                step=1,
                disabled=(not desab_dados_auto),
                key="wiz_max_desab_auto",
            )
            tol_alvo_pct = ob4.selectbox(
                "Tolerância alerta:",
                options=[10, 15, 20],
                index=1,
                format_func=lambda x: f"±{x}%",
                key="wiz_tol_alvo_pct",
                help="Se o melhor modelo dentro da NBR ficar mais distante que esta tolerância frente ao alvo, o robô emite alerta pedindo novos dados.",
            )

            lbl_btn_auto = (
                f"✨ Rodar Auto-Simulações + Busca de Valor ({fmt_moeda_ptbr(v_tot_alvo_efetivo)})"
                if (modo_busca_ativo and v_tot_alvo_efetivo > 0)
                else "✨ Rodar Auto-Simulações Inteligentes (Somente Modelos Enquadrados na NBR)"
            )
            if st.button(lbl_btn_auto, type="primary", use_container_width=True, key="e4_btn_rodar_auto_sim"):
                prog_opt = st.progress(0.0)
                with st.status("🤖 Rodando Auto-Simulações + Busca de Valor dentro da ABNT NBR 14.653-2...", expanded=True) as st_opt:
                    if (
                        st.session_state.get("modo_busca_valor") == "mercado"
                        and not tem_web_e4
                        and bool(api_key)
                        and bool(str(meta.get("cidade") or "").strip())
                    ):
                        st.write("🌐 Consultando imóveis assemelhados na região para calibrar o Valor de Mercado antes das simulações...")
                        try:
                            res_m_auto = estimar_valor_mercado_regional_web(
                                api_key=api_key,
                                meta=meta,
                                av_valores=st.session_state.get("av_valores_vars"),
                            )
                            if res_m_auto and res_m_auto.get("sucesso") and float(res_m_auto.get("vu_medio") or 0) > 0:
                                st.session_state["mercado_regional_res"] = res_m_auto
                                st.session_state["mercado_regional_chave"] = (
                                    f"{meta.get('cidade')}|{meta.get('bairro')}|{meta.get('tipologia')}|{round(area_av_e4, 1)}"
                                )
                                vu_alvo_efetivo = float(res_m_auto["vu_medio"])
                                v_tot_alvo_efetivo = float(res_m_auto.get("valor_total_medio") or (vu_alvo_efetivo * area_av_e4))
                                st.write(f"📌 Valor de Mercado apurado na web: **{fmt_moeda_ptbr(v_tot_alvo_efetivo)}** ({fmt_moeda_ptbr(vu_alvo_efetivo)}/m²).")
                        except Exception:
                            st.write("ℹ️ Usando referência de mercado local da própria base.")

                    st.write(
                        f"📊 Testando combinações de {int(min_v_auto)} a {int(max_v_auto)} variáveis dentre **{len(vars_candidatas)} disponíveis** "
                        + (f"buscando proximidade a **{fmt_moeda_ptbr(v_tot_alvo_efetivo)}** ({fmt_moeda_ptbr(vu_alvo_efetivo)}/m²) " if (modo_busca_ativo and vu_alvo_efetivo) else "")
                        + "respeitando rigorosamente a ABNT NBR 14.653-2 (Sig. ≤ 9,9% priorizado, nunca > 29,9% e FIV < 10)..."
                    )
                    top_mods, diag_opt = otimizar_modelos_nbr(
                        df_trab=df_trab,
                        vars_candidatas=vars_candidatas,
                        col_y=col_vu,
                        dados_ia=st.session_state["dados_rascunho_ia"],
                        meta=meta,
                        modo_sw=st.session_state["modo_software"],
                        vars_obrigatorias=vars_obrig_sel,
                        min_vars=int(min_v_auto),
                        max_vars=int(max_v_auto),
                        permitir_desabilitar_dados=desab_dados_auto,
                        max_dados_desab=int(max_desab_auto),
                        sig_limite=sig_limite_sel,
                        exigir_var_terreno=exigir_terreno_auto,
                        vu_ref_mercado=vu_alvo_efetivo,
                        modo_busca_valor=modo_busca_ativo,
                        tolerancia_alvo_pct=float(tol_alvo_pct),
                        callback_progresso=lambda p: prog_opt.progress(min(1.0, p)),
                    )
                    st.session_state["sugestoes_modelos_nbr"] = top_mods
                    st.session_state["diag_otimizacao_nbr"] = diag_opt
                    st.session_state["total_combos_testadas"] = diag_opt.get("total_testadas", 0)
                    if top_mods and not diag_opt.get("precisa_mais_dados_alvo"):
                        st_opt.update(
                            label=f"✅ {diag_opt['total_testadas']} combinações simuladas — Top {len(top_mods)} modelos ENQUADRADOS NA NBR prontos!",
                            state="complete",
                            expanded=False,
                        )
                    elif top_mods and diag_opt.get("precisa_mais_dados_alvo"):
                        st_opt.update(
                            label=f"⚠️ {diag_opt['total_testadas']} combinações simuladas — modelos na NBR encontrados, mas distantes do alvo (novos dados recomendados).",
                            state="complete",
                            expanded=False,
                        )
                    else:
                        st_opt.update(label="🚨 Nenhum modelo atendeu à NBR 14.653-2 — base precisa de mais dados.", state="error", expanded=True)

            diag_opt_st = st.session_state.get("diag_otimizacao_nbr")
            if diag_opt_st and diag_opt_st.get("precisa_mais_dados"):
                st.error(
                    f"🚨 **ATENÇÃO — BASE PRECISA DE MAIS DADOS:** {diag_opt_st['motivo_alerta']}  \n"
                    f"💡 Recomendação: adicione pelo menos **+{diag_opt_st['dados_sugeridos_buscar']} novas amostras** semelhantes na Etapa 3."
                )
                if st.button("🌐 Ir para Etapa 3 Buscar Mais Dados na Internet", type="primary", use_container_width=True, key="wiz_opt_go_e3"):
                    st.session_state["etapa"] = 3
                    st.rerun()
            elif diag_opt_st and diag_opt_st.get("precisa_mais_dados_alvo"):
                st.error(f"🚨 {diag_opt_st['motivo_alerta']}")
                if st.button("🌐 Ir para Etapa 3 Adicionar Mais Amostras Nessa Faixa de Valor", type="primary", use_container_width=True, key="wiz_opt_go_e3_alvo"):
                    st.session_state["etapa"] = 3
                    st.rerun()
            elif diag_opt_st and diag_opt_st.get("motivo_alerta"):
                st.warning(f"⚠️ {diag_opt_st['motivo_alerta']}")

            sugestoes = st.session_state.get("sugestoes_modelos_nbr") or []
            if sugestoes:
                vu_alvo_d = (diag_opt_st or {}).get("vu_alvo_usado")
                tit_alvo_s = f" · Alvo: {fmt_moeda_ptbr(float(vu_alvo_d) * area_av_e4)}" if (vu_alvo_d and area_av_e4 > 0) else ""
                st.markdown(f"**🏆 Top {len(sugestoes)} Modelos Aprovados na NBR 14.653-2 (de {st.session_state.get('total_combos_testadas', 0)} combinações testadas{tit_alvo_s}):**")
                linhas_rank = []
                for idx_r, item_r in enumerate(sugestoes, start=1):
                    v_r = item_r["res"]["vencedor"]
                    d_r = item_r["res"]["diagnosticos"]
                    ap_r = item_r["res"].get("avaliando_pred") or {}
                    n_out_r = len(item_r["outliers_desabilitados"])
                    desv_a = item_r.get("desvio_alvo_pct")
                    if desv_a is not None:
                        sinal_d = "🟢" if abs(desv_a) <= 10.0 else ("🟡" if abs(desv_a) <= 15.0 else "🔴")
                        desv_str = f"{sinal_d} {desv_a:+.1f}%".replace(".", ",")
                    else:
                        desv_str = "—"
                    linhas_rank.append({
                        "Rank": f"#{idx_r}",
                        "Norma NBR": "✅ Meta OK" if item_r.get("atende_meta") else "✅ NBR (≤30%)",
                        "Score": item_r["score"],
                        "Variáveis Sugeridas": ", ".join(item_r["vars"]),
                        "Dados (n)": item_r["res"]["micro"]["n_valido"],
                        "Desab.": n_out_r,
                        "Sig. Máx.": f"{v_r['max_sig_pct']:.2f}% ({d_r['g_reg']})",
                        "IC 80%": f"{ap_r.get('amplitude_ic80_pct', 0):.2f}% ({ap_r.get('grau_precisao', '—')})" if ap_r else "—",
                        "FIV Máx.": round(float(d_r["max_vif"]), 2),
                        "R² aj.": round(float(v_r["r2_adj"]), 4),
                        "Valor Total Est.": fmt_moeda_ptbr(ap_r.get("valor_total_mediana", 0.0)) if ap_r else "—",
                        "Desvio vs. Alvo": desv_str,
                    })
                st.dataframe(pd.DataFrame(linhas_rank), use_container_width=True, hide_index=True)

                st.caption("Clique em um modelo abaixo para aplicar suas variáveis e dados desabilitados e ir direto para o Resultado:")
                cols_ap = st.columns(len(sugestoes))
                for idx_r, item_r in enumerate(sugestoes):
                    lbl_ap = f"✅ Usar #{idx_r + 1} (Score {item_r['score']:.0f})"
                    if cols_ap[idx_r].button(lbl_ap, type="primary" if idx_r == 0 else "secondary", use_container_width=True, key=f"wiz_apply_opt_{idx_r}"):
                        st.session_state["vars_selecionadas"] = list(item_r["vars"])
                        st.session_state["wiz_vars_manuais_sel"] = list(item_r["vars"])
                        st.session_state["av_valores_vars"] = dict(item_r["av_valores"])
                        st.session_state["ultimo_resultado"] = item_r["res"]
                        st.session_state["ultimo_col_y"] = col_vu
                        st.session_state["ultimo_df_trab"] = item_r["df_trab_usado"].copy()
                        st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(item_r["outliers_desabilitados"])
                        st.session_state["calculo_salvo_drive"] = False
                        st.session_state["info_salvamento_drive"] = ""
                        st.session_state["aderencia_web_res"] = None
                        st.session_state["aderencia_web_chave"] = ""
                        st.session_state["etapa"] = 5
                        st.rerun()

        st.divider()
        c_man_h1, c_man_h2 = st.columns([3.0, 1.0])
        c_man_h1.subheader("🎛️ Ou selecione manualmente as variáveis do modelo")

        vars_ast_desab = set(st.session_state.get("vars_desabilitadas_asterisco") or [])
        if vars_ast_desab:
            st.caption(f"📌 Variáveis detectadas com `*` (desabilitadas no SisReN): **{', '.join(sorted(vars_ast_desab))}** (mantidas desmarcadas por padrão).")

        def _calcular_sugestao_padrao_vars():
            cands_ativos_ast = [v for v in vars_candidatas if v not in vars_ast_desab]
            base_def = cands_ativos_ast if cands_ativos_ast else vars_candidatas
            sug = list(base_def[: min(5, len(base_def))])
            if str(meta.get("tipologia", "")).strip().lower() == "casa":
                var_t_def = next((v for v in base_def if _eh_variavel_terreno(v)), None)
                if var_t_def and var_t_def not in sug:
                    sug.append(var_t_def)
            return sug

        # Inicialização estável (corrigido: NÃO recria o multiselect a cada clique nem desmarca opções!)
        cands_sig = tuple(vars_candidatas)
        if "wiz_vars_manuais_sel" not in st.session_state:
            prev_v = [v for v in (st.session_state.get("vars_selecionadas") or []) if v in vars_candidatas]
            st.session_state["wiz_vars_manuais_sel"] = prev_v if prev_v else _calcular_sugestao_padrao_vars()
            st.session_state["_vars_manuais_inited_sig"] = cands_sig
        else:
            filtradas = [v for v in st.session_state["wiz_vars_manuais_sel"] if v in vars_candidatas]
            if st.session_state.get("_vars_manuais_inited_sig") != cands_sig and len(filtradas) == 0 and len(st.session_state["wiz_vars_manuais_sel"]) > 0:
                filtradas = _calcular_sugestao_padrao_vars()
            st.session_state["wiz_vars_manuais_sel"] = filtradas
            st.session_state["_vars_manuais_inited_sig"] = cands_sig

        if c_man_h2.button("🔄 Sugestão Padrão", use_container_width=True, key="e4_btn_reset_vars_padrao"):
            sug_p = _calcular_sugestao_padrao_vars()
            st.session_state["wiz_vars_manuais_sel"] = list(sug_p)
            st.session_state["vars_selecionadas"] = list(sug_p)
            st.rerun()

        vars_sel = st.multiselect(
            "Selecione as variáveis independentes que você quer usar no cálculo:",
            options=vars_candidatas,
            key="wiz_vars_manuais_sel",
        )
        st.session_state["vars_selecionadas"] = list(vars_sel)

        if str(meta.get("tipologia", "")).strip().lower() == "casa" and vars_sel and not any(_eh_variavel_terreno(v) for v in vars_sel):
            st.warning(
                "🏡 **Regra para Casas (CAIXA):** nenhuma variável de terreno está selecionada. "
                "Inclua **`Área Terreno (m²)`** ou **`Relação Terreno/Construção`** no modelo."
            )

        # Alerta imediato na Etapa 4 se Estado de Conservação estiver na escala antiga 1–4
        diag_cons_e4 = diagnosticar_escala_conservacao(df_trab)
        if diag_cons_e4["escala_suspeita_1_4"]:
            st.error(
                f"🚨 **Estado de Conservação fora do padrão 1–6 CAIXA:** {diag_cons_e4['motivo_escala']} "
                "Volte na **Etapa 3 → 🔧 Estado de Conservação** para converter 1–4 → 1–6 e estimar os dados antes de rodar."
            )

        # Termômetro de Micronumerosidade ao vivo (Global + Por Nível/Classe NBR 14.653-2, Anexo A, item A.2.1)
        if vars_sel:
            df_comp_e4 = df_trab.dropna(subset=vars_sel + [col_vu])
            n_comp = int(len(df_comp_e4))
            n_min = 3 * (len(vars_sel) + 1)
            mn_e4 = verificar_micronumerosidade_niveis(df_comp_e4, vars_sel)

            if n_comp >= n_min and mn_e4["ok"]:
                st.success(
                    f"✅ **Micronumerosidade OK (Global e por Nível — NBR 14.653-2):** "
                    f"{n_comp} amostras completas para {len(vars_sel)} variável(is) (mín. global: {n_min} · mín. por nível qualitativo: {mn_e4['min_nbr']})."
                )
            elif n_comp < n_min:
                st.error(
                    f"🚫 **Atenção à Micronumerosidade Global:** {n_comp} amostras completas para {len(vars_sel)} variáveis "
                    f"(mínimo NBR: {n_min}). Reduza variáveis ou complete dados na Etapa 3."
                )
            if not mn_e4["ok"]:
                st.error(
                    f"🚨 **VIOLAÇÃO DE MICRONUMEROSIDADE POR NÍVEL (NBR 14.653-2, Anexo A, item A.2.1):**  \n"
                    f"{mn_e4['resumo_str']}.  \n"
                    "Ter apenas 1 ou 2 dados em um nível de variável qualitativa/código alocado (ex.: 1 único dado com Conservação 6) "
                    "viola a norma e distorce a regressão!"
                )
                cm_fix1, cm_fix2 = st.columns(2)
                if cm_fix1.button(
                    f"✂️ Desabilitar (*) {len(mn_e4['indices_isolados'])} dado(s) de nível isolado na base",
                    type="primary",
                    use_container_width=True,
                    key="e4_btn_desab_isolados",
                ):
                    df_p_up = st.session_state["df_pesquisa"].copy()
                    if "Habilitado" not in df_p_up.columns:
                        df_p_up["Habilitado"] = True
                    for idx_iso in mn_e4["indices_isolados"]:
                        if idx_iso in df_p_up.index:
                            df_p_up.at[idx_iso, "Habilitado"] = False
                            if "Rastreio_Detetive" in df_p_up.columns:
                                df_p_up.at[idx_iso, "Rastreio_Detetive"] = _append_rastreio(
                                    df_p_up.at[idx_iso, "Rastreio_Detetive"], "Desabilitado (*) — nível isolado (NBR A.2.1)"
                                )
                    st.session_state["df_pesquisa"] = df_p_up
                    st.rerun()
                if cm_fix2.button("🔧 Ajustar / Reagrupar Escala na Etapa 3", use_container_width=True, key="e4_btn_go_e3_micro"):
                    st.session_state["etapa"] = 3
                    st.rerun()

        # Valores do Avaliando para cada variável escolhida
        st.subheader("🎯 Valores do Imóvel Avaliando nas Variáveis Escolhidas")
        st.caption("Se você subiu o Laudo Rascunho na Etapa 2, os valores encontrados já vêm pré-preenchidos. Confira ou ajuste:")
        av_valores = {"AREA_PRINCIPAL": float(meta["area_principal"])}
        if vars_sel:
            idade_rasc = _parse_float_seguro(
                (st.session_state.get("dados_rascunho_ia") or {}).get("idade_aparente")
                or (st.session_state.get("dados_rascunho_ia") or {}).get("idade")
            )
            if idade_rasc is not None and idade_rasc >= 3:
                st.caption(
                    f"🛡️ **Conferência automática:** Área Principal sincronizada da Etapa 2 (**{meta['area_principal']:.2f} m²**) · "
                    f"Idade aparente detectada (**{int(round(idade_rasc))} anos**) — Estado de Conservação travado em no máximo **5 (Bom)** (não usar 6 = Novo)."
                )
            else:
                st.caption(f"📐 Área Principal sincronizada da Etapa 2: **{meta['area_principal']:.2f} m²** (confira se todas as variáveis abaixo batem com o laudo rascunho).")
            cols_av = st.columns(min(4, len(vars_sel)))
            for idx_v, v in enumerate(vars_sel):
                val_sug = sugerir_valor_avaliando_por_coluna(v, df_trab, st.session_state["dados_rascunho_ia"], meta=meta)
                av_valores[v] = cols_av[idx_v % len(cols_av)].number_input(
                    f"{v}",
                    value=float(val_sug),
                    key=f"wiz_av_{v}",
                )

        otimizar_dados_manual = st.checkbox(
            "🎯 Otimizar automaticamente dados (habilitar/desabilitar) ao rodar para manter TODAS as variáveis ≤ 9,9% (Grau III) e aderência ao valor-alvo",
            value=True,
            key="wiz_opt_dados_manual",
            help="Se alguma variável escolhida ficar acima de 9,9% ou o valor divergir do alvo, o robô testa desabilitar e reabilitar dados influentes (DFBETA/Resíduo/Cook) até enquadrar em Grau III.",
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
                ref_loc_m = estimar_referencia_local_amostra(df_trab, meta, av_valores, col_vu)
                vu_ref_m = vu_alvo_efetivo if (vu_alvo_efetivo and vu_alvo_efetivo > 0) else (ref_loc_m["vu_medio"] if ref_loc_m else None)
                with st.spinner("Testando transformações SisReN (ln(y), y, 1/y) e otimizando dados habilitados/desabilitados para ≤ 9,9%..."):
                    res = _construir_resultado_sisren(
                        df_base=df_trab,
                        vars_x=vars_sel,
                        col_y=col_vu,
                        avaliando=av_valores,
                        modo=st.session_state["modo_software"],
                        sig_limite=9.9,
                        vu_ref_mercado=vu_ref_m,
                        modo_busca_valor=modo_busca_ativo,
                    )
                    df_usado_m = df_trab.copy()
                    out_map_m = {}
                    if otimizar_dados_manual and res and res.get("sucesso"):
                        sig_ini_m = float(res["vencedor"].get("max_sig_pct", 100.0))
                        vu_ini_m = float((res.get("avaliando_pred") or {}).get("vu_mediana") or 0.0)
                        desv_ini_m = abs(vu_ini_m - float(vu_ref_m)) / float(vu_ref_m) if (vu_ref_m and vu_ini_m > 0) else 0.0
                        precisa_podar_m = (
                            sig_ini_m > 9.9
                            or float(res["vencedor"].get("r2_adj", 0.0)) < 0.85
                            or (modo_busca_ativo and desv_ini_m > 0.08)
                        )
                        if precisa_podar_m:
                            cands_m = _podar_dados_para_eficiencia(
                                df_inicial=df_trab,
                                comb=list(vars_sel),
                                col_y=col_vu,
                                av_sub=dict(av_valores),
                                modo_sw=st.session_state["modo_software"],
                                res_inicial=res,
                                max_desab=min(14, max(4, int(len(df_trab) * 0.30))),
                                sig_limite=9.9,
                                max_testes_por_passo=8,
                                vu_ref_mercado=vu_ref_m,
                                modo_busca_valor=modo_busca_ativo,
                                max_checkpoints_eval=3,
                            )
                            if cands_m:
                                cands_m.sort(key=lambda x: (x["atende_meta"], x["atende_norma"], x["score"]), reverse=True)
                                mel_m = cands_m[0]
                                sc_ini_m = _pontuar_modelo_nbr(
                                    res,
                                    n_dados_desab=0,
                                    sig_limite=9.9,
                                    vu_ref_mercado=vu_ref_m,
                                    modo_busca_valor=modo_busca_ativo,
                                )
                                if (mel_m["atende_meta"] and sig_ini_m > 9.9) or (mel_m["score"] > sc_ini_m + 3.0):
                                    res = mel_m["res"]
                                    df_usado_m = mel_m["df_trab_usado"].copy()
                                    out_map_m = _formatar_mapa_desabilitados(mel_m["outliers_desabilitados"])

                st.session_state["ultimo_resultado"] = res
                st.session_state["ultimo_col_y"] = col_vu
                st.session_state["ultimo_df_trab"] = df_usado_m
                st.session_state["av_valores_vars"] = dict(av_valores)
                st.session_state["calculo_salvo_drive"] = False
                st.session_state["info_salvamento_drive"] = ""
                st.session_state["outliers_desabilitados_map"] = out_map_m
                st.session_state["aderencia_web_res"] = None
                st.session_state["aderencia_web_chave"] = ""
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

        # Identifica qual variável tem a maior significância (p-valor)
        pvals_dict = venc.get("pvals_pct") or {}
        var_pior_sig = max(pvals_dict, key=lambda k: pvals_dict[k]) if pvals_dict else ""
        val_pior_sig = float(pvals_dict.get(var_pior_sig, venc["max_sig_pct"])) if var_pior_sig else float(venc["max_sig_pct"])

        # KPIs com distinção explícita entre GRAU DE FUNDAMENTAÇÃO e GRAU DE PRECISÃO (NBR 14.653-2)
        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("R² (Modelo)", f"{venc['r2']:.4f}", f"Orig: {venc['r2_orig']:.4f}")
        k2.metric("AICc (Akaike)", f"{venc['aicc']:.2f}", f"R² aj: {venc['r2_adj']:.4f}")
        k3.metric(
            "Sig. Máx. Regressores",
            f"{val_pior_sig:.2f}%".replace(".", ","),
            f"Fundamentação: {diag['g_reg']}",
            help="NBR 14.653-2 (Tabela 1 — Grau de Fundamentação, item 6): significância máxima dos regressores ≤10% = Grau III | ≤20% = Grau II | ≤30% = Grau I.",
        )
        k4.metric("FIV Máximo", f"{diag['max_vif']:.2f}", "OK < 5" if diag["max_vif"] < 5 else "Atenção")
        k5.metric(
            "Amostra (n)",
            f"{res['micro']['n_valido']}",
            f"Fundamentação: {diag['g_dados']}",
            help="NBR 14.653-2 (Tabela 1 — Grau de Fundamentação, item 3): quantidade mínima de dados de mercado.",
        )

        # ==============================================================
        # SEMÁFORO DE SIGNIFICÂNCIA DE TODAS AS VARIÁVEIS (IMEDIATO)
        # <= 9,9% Verde | > 9,9% Amarelo | > 29,9% Vermelho
        # ==============================================================
        st.markdown("##### 🚦 Significância Individual das Variáveis (p-valor)")
        if pvals_dict:
            sig_cols = st.columns(min(4, len(res["vars_ativas"])))
            for idx_s, v_nome in enumerate(res["vars_ativas"]):
                s_pct = float(pvals_dict.get(v_nome, 100.0))
                s_fmt = f"{s_pct:.2f}%".replace(".", ",")
                transf_v = venc["transf_x"].get(v_nome, "x")
                box_col = sig_cols[idx_s % len(sig_cols)]
                if s_pct > 29.9:
                    box_col.error(f"🔴 **{v_nome}** ({transf_v})  \nSig.: **{s_fmt}** — Fora da norma (>29,9%)")
                elif s_pct > 9.9:
                    grau_am = "Grau I" if s_pct > 20.0 else "Grau II"
                    box_col.warning(f"🟡 **{v_nome}** ({transf_v})  \nSig.: **{s_fmt}** — Alerta (>9,9% • {grau_am})")
                else:
                    box_col.success(f"🟢 **{v_nome}** ({transf_v})  \nSig.: **{s_fmt}** — OK (Grau III)")

        # Barra de controle se houver dados desabilitados na otimização (permite reabilitar todos)
        out_map_e5 = st.session_state.get("outliers_desabilitados_map") or {}
        if out_map_e5:
            c_re1, c_re2 = st.columns([2.8, 1.2])
            c_re1.info(
                f"✂️ **{len(out_map_e5)} dado(s) desabilitado(s) pelo robô** para otimizar significância/eficiência "
                "(veja quais dados e o motivo exato na aba 2 do Kit de Replicação abaixo)."
            )
            if c_re2.button("🔄 Reabilitar Todos os Dados", use_container_width=True, key="e5_reabilitar_todos"):
                df_full_re = st.session_state["df_pesquisa"].copy()
                for c_r in res["vars_ativas"] + [st.session_state["ultimo_col_y"]]:
                    if c_r in df_full_re.columns:
                        df_full_re[c_r] = _normalizar_num_ptbr(df_full_re[c_r])
                with st.spinner("Recalculando com todos os dados reabilitados..."):
                    res_re = _construir_resultado_sisren(
                        df_base=df_full_re,
                        vars_x=res["vars_ativas"],
                        col_y=st.session_state["ultimo_col_y"],
                        avaliando=st.session_state["av_valores_vars"],
                        modo=modo_sw,
                        sig_limite=9.9,
                    )
                st.session_state["ultimo_resultado"] = res_re
                st.session_state["ultimo_df_trab"] = df_full_re.copy()
                st.session_state["outliers_desabilitados_map"] = {}
                st.session_state["calculo_salvo_drive"] = False
                st.session_state["info_salvamento_drive"] = ""
                st.session_state["aderencia_web_res"] = None
                st.rerun()

        # Alerta / Bloqueio normativo de Micronumerosidade por Nível (ABNT NBR 14.653-2, Anexo A, item A.2.1)
        mn_e5 = (res.get("micro") or {}).get("niveis") or {}
        if mn_e5 and not mn_e5.get("ok", True):
            st.error(
                f"🚨 **VIOLAÇÃO DE MICRONUMEROSIDADE POR NÍVEL (ABNT NBR 14.653-2, Anexo A, item A.2.1):**  \n"
                f"{mn_e5.get('resumo_str', '')}.  \n"
                "Níveis isolados em variáveis qualitativas/códigos alocados invalidam a regressão na auditoria CAIXA."
            )
            cm5_1, cm5_2 = st.columns(2)
            idxs_iso_e5 = list(mn_e5.get("indices_isolados") or [])
            if idxs_iso_e5 and cm5_1.button(
                f"✂️ Desabilitar {len(idxs_iso_e5)} dado(s) isolado(s) e Recalcular",
                type="primary",
                use_container_width=True,
                key="e5_btn_fix_micro_niveis",
            ):
                df_t_e5 = st.session_state["ultimo_df_trab"].drop(
                    index=[i for i in idxs_iso_e5 if i in st.session_state["ultimo_df_trab"].index]
                ).copy()
                with st.spinner("Recalculando sem os dados de níveis isolados..."):
                    res_fix_mn = _construir_resultado_sisren(
                        df_base=df_t_e5,
                        vars_x=res["vars_ativas"],
                        col_y=st.session_state["ultimo_col_y"],
                        avaliando=st.session_state["av_valores_vars"],
                        modo=modo_sw,
                        sig_limite=9.9,
                    )
                novo_map_mn = dict(out_map_e5)
                mot_mn_e5 = f"Micronumerosidade NBR A.2.1 ({mn_e5.get('resumo_str', 'nível isolado')[:70]})"
                for idx_im in idxs_iso_e5:
                    novo_map_mn[idx_im] = (0.0, mot_mn_e5)
                st.session_state["ultimo_resultado"] = res_fix_mn
                st.session_state["ultimo_df_trab"] = df_t_e5
                st.session_state["outliers_desabilitados_map"] = novo_map_mn
                st.session_state["calculo_salvo_drive"] = False
                st.session_state["info_salvamento_drive"] = ""
                st.session_state["aderencia_web_res"] = None
                st.rerun()
            if cm5_2.button("🔧 Ajustar Escala / Dados na Etapa 3", use_container_width=True, key="e5_btn_go_e3_micro"):
                st.session_state["etapa"] = 3
                st.rerun()

        # Diagnóstico normativo ABNT NBR 14.653-2 (Bloqueio visual para Sig > 29,9% + Otimização dirigida de dados/variáveis)
        eh_casa_e5 = str(meta.get("tipologia", "")).strip().lower() == "casa"
        vars_fora_norma = [f"`{k}` ({float(v):.2f}%)" for k, v in pvals_dict.items() if float(v) > 29.9]

        def _rodar_poda_mesmas_vars(sig_meta_alvo):
            with st.spinner("Testando desabilitar dados de maior influência (DFBETA/Cook/Resíduo) mantendo suas variáveis..."):
                cands_same = _podar_dados_para_eficiencia(
                    df_inicial=st.session_state["ultimo_df_trab"],
                    comb=list(res["vars_ativas"]),
                    col_y=st.session_state["ultimo_col_y"],
                    av_sub=dict(st.session_state["av_valores_vars"]),
                    modo_sw=modo_sw,
                    res_inicial=res,
                    max_desab=14,
                    sig_limite=sig_meta_alvo,
                    max_testes_por_passo=8,
                )
            if not cands_same:
                return None, "Desabilitar dados isolados não reduziu a significância mantendo exatamente essas variáveis."
            cands_same.sort(key=lambda x: (x["atende_meta"], x["atende_norma"], x["score"]), reverse=True)
            melhor_s = cands_same[0]
            return melhor_s, ""

        if vars_fora_norma:
            st.error(
                f"🚨 **MODELO FORA DA NORMA ABNT NBR 14.653-2 (Tabela 1, item 6):** "
                f"variável(is) acima de 29,9%: **{', '.join(vars_fora_norma)}**. "
                "Use os botões abaixo para o robô desabilitar dados influentes (DFBETA) mantendo suas variáveis ou buscar a melhor combinação dentro da norma"
                + (" (sempre mantendo variável de terreno para Casas)." if eh_casa_e5 else ".")
            )
            cb_o1, cb_o2, cb_o3 = st.columns([1.6, 1.7, 1.1])
            if cb_o1.button(
                "🎯 Ajustar Dados (Manter Estas Variáveis)",
                type="primary",
                use_container_width=True,
                key="e5_podar_same_vars_30",
                help="Mantém exatamente as variáveis atuais (incluindo terreno) e desabilita os dados de maior influência (DFBETA/Resíduo) para tentar reduzir a significância.",
            ):
                melhor_s, msg_err = _rodar_poda_mesmas_vars(sig_meta_alvo=20.0)
                if melhor_s is not None:
                    novo_map = dict(out_map_e5)
                    novo_map.update(_formatar_mapa_desabilitados(melhor_s["outliers_desabilitados"]))
                    st.session_state["ultimo_resultado"] = melhor_s["res"]
                    st.session_state["ultimo_df_trab"] = melhor_s["df_trab_usado"].copy()
                    st.session_state["outliers_desabilitados_map"] = novo_map
                    st.session_state["calculo_salvo_drive"] = False
                    st.session_state["info_salvamento_drive"] = ""
                    st.session_state["aderencia_web_res"] = None
                    st.rerun()
                else:
                    st.warning(f"⚠️ {msg_err} Tente **🤖 Auto-Corrigir (Variáveis + Dados)** ou busque mais amostras na Etapa 3.")

            if cb_o2.button(
                "🤖 Auto-Corrigir (Variáveis + Dados na NBR)",
                use_container_width=True,
                key="e5_auto_fix_nbr",
            ):
                df_base_e5 = st.session_state["df_pesquisa"].copy()
                vars_cand_e5 = [
                    c for c in df_base_e5.columns
                    if not any(k in c.upper() for k in IGNORA_COLUNAS_VAR)
                    and _normalizar_num_ptbr(df_base_e5[c]).notna().sum() >= 3
                    and _normalizar_num_ptbr(df_base_e5[c]).nunique() >= 2
                ]
                for c_n5 in vars_cand_e5 + [st.session_state["ultimo_col_y"]]:
                    df_base_e5[c_n5] = _normalizar_num_ptbr(df_base_e5[c_n5])
                with st.spinner("Testando combinações (com terreno p/ Casas) e desabilitando dados influentes via DFBETA/Resíduo..."):
                    top_fix, diag_fix = otimizar_modelos_nbr(
                        df_trab=df_base_e5,
                        vars_candidatas=vars_cand_e5,
                        col_y=st.session_state["ultimo_col_y"],
                        dados_ia=st.session_state["dados_rascunho_ia"],
                        meta=meta,
                        modo_sw=modo_sw,
                        min_vars=min(2, len(vars_cand_e5)),
                        max_vars=min(5, len(vars_cand_e5)),
                        permitir_desabilitar_dados=True,
                        max_dados_desab=14,
                        sig_limite=9.9,
                        exigir_var_terreno=eh_casa_e5,
                    )
                if top_fix:
                    melhor_f = top_fix[0]
                    st.session_state["vars_selecionadas"] = list(melhor_f["vars"])
                    st.session_state["wiz_vars_manuais_sel"] = list(melhor_f["vars"])
                    st.session_state["av_valores_vars"] = dict(melhor_f["av_valores"])
                    st.session_state["ultimo_resultado"] = melhor_f["res"]
                    st.session_state["ultimo_df_trab"] = melhor_f["df_trab_usado"].copy()
                    st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(melhor_f["outliers_desabilitados"])
                    st.session_state["calculo_salvo_drive"] = False
                    st.session_state["info_salvamento_drive"] = ""
                    st.session_state["aderencia_web_res"] = None
                    st.rerun()
                else:
                    st.error(
                        f"🚨 **PRECISA DE MAIS DADOS NA BASE:** {diag_fix.get('motivo_alerta', 'Nenhum modelo atingiu ≤ 30% de significância.')} "
                        f"Recomendado buscar **+{diag_fix.get('dados_sugeridos_buscar', 8)} amostras** na Etapa 3."
                    )

            if cb_o3.button("🌐 Mais Dados (Etapa 3)", use_container_width=True, key="e5_go_e3_more"):
                st.session_state["etapa"] = 3
                st.rerun()

        elif var_pior_sig and val_pior_sig > 9.9:
            lim_txt = "Grau I de Fundamentação (limite 30%)" if val_pior_sig > 20.0 else "Grau II de Fundamentação (limite 20%)"
            st.warning(
                f"⚠️ **Significância acima de 9,9% em `{var_pior_sig}` ({val_pior_sig:.2f}%):** "
                f"puxando o item 6 da Tabela 1 para **{lim_txt}** (≤9,9% = Grau III | ≤20% = Grau II | ≤30% = Grau I)."
            )
            c_s1, c_s2 = st.columns(2)
            if c_s1.button(
                "🎯 Ajustar Dados p/ Grau III (Manter Estas Variáveis)",
                type="primary",
                use_container_width=True,
                key="e5_podar_same_vars_99",
            ):
                melhor_s, msg_err = _rodar_poda_mesmas_vars(sig_meta_alvo=9.9)
                if melhor_s is not None:
                    novo_map = dict(out_map_e5)
                    novo_map.update(_formatar_mapa_desabilitados(melhor_s["outliers_desabilitados"]))
                    st.session_state["ultimo_resultado"] = melhor_s["res"]
                    st.session_state["ultimo_df_trab"] = melhor_s["df_trab_usado"].copy()
                    st.session_state["outliers_desabilitados_map"] = novo_map
                    st.session_state["calculo_salvo_drive"] = False
                    st.session_state["info_salvamento_drive"] = ""
                    st.session_state["aderencia_web_res"] = None
                    st.rerun()
                else:
                    st.info(f"ℹ️ {msg_err}")

            pode_remover_pior = len(res["vars_ativas"]) > 1 and not (
                eh_casa_e5 and _eh_variavel_terreno(var_pior_sig) and sum(1 for v in res["vars_ativas"] if _eh_variavel_terreno(v)) == 1
            )
            if pode_remover_pior and c_s2.button(
                f"⚡ Re-rodar sem `{var_pior_sig}`",
                use_container_width=True,
                key="e5_drop_worst_99",
            ):
                novas_vars = [v for v in res["vars_ativas"] if v != var_pior_sig]
                novos_av = {k: v for k, v in st.session_state["av_valores_vars"].items() if k != var_pior_sig}
                with st.spinner(f"Recalculando modelo sem {var_pior_sig}..."):
                    res_novo = _construir_resultado_sisren(
                        df_base=st.session_state["ultimo_df_trab"],
                        vars_x=novas_vars,
                        col_y=st.session_state["ultimo_col_y"],
                        avaliando=novos_av,
                        modo=modo_sw,
                        sig_limite=9.9,
                    )
                st.session_state["vars_selecionadas"] = novas_vars
                st.session_state["wiz_vars_manuais_sel"] = list(novas_vars)
                st.session_state["av_valores_vars"] = novos_av
                st.session_state["ultimo_resultado"] = res_novo
                st.session_state["calculo_salvo_drive"] = False
                st.session_state["info_salvamento_drive"] = ""
                st.session_state["aderencia_web_res"] = None
                st.rerun()

        # ==============================================================
        # DESTAQUE DOS PARÂMETROS DO AVALIANDO USADOS NO CÁLCULO
        # ==============================================================
        st.subheader("📌 Parâmetros do Imóvel Avaliando Usados no Cálculo")
        av_vals_map = st.session_state.get("av_valores_vars") or {}
        itens_param = [
            f"📐 **Área Principal (para Valor Total):** {float(meta.get('area_principal') or 0):.2f} m²".replace(".", ","),
        ]
        for v_p in res["vars_ativas"]:
            if v_p in av_vals_map and av_vals_map[v_p] is not None:
                desc_p = _explicar_indice_variavel(v_p, float(av_vals_map[v_p]))
                itens_param.append(f"🔹 **{desc_p}**")

        local_cab = " — ".join([x for x in [meta.get("endereco"), meta.get("bairro"), meta.get("cidade")] if str(x or "").strip()])
        st.info(
            (f"🏠 **{meta.get('tipologia', 'Imóvel')}** · {local_cab}  \n" if local_cab else "")
            + "  |  ".join(itens_param)
        )

        if av_p:
            st.subheader("🎯 Valor Estimado para o Avaliando")
            v_tot_med = float(av_p.get("valor_total_mediana") or 0.0)
            vu_med = float(av_p.get("vu_mediana") or 0.0)
            arb_tot_inf = v_tot_med * 0.85 if v_tot_med > 0 else float(av_p.get("arbitrio_inf") or 0.0)
            arb_tot_sup = v_tot_med * 1.15 if v_tot_med > 0 else float(av_p.get("arbitrio_sup") or 0.0)

            a1, a2, a3 = st.columns(3)
            a1.metric("Valor Unitário (Mediana)", f"{fmt_moeda_ptbr(vu_med)}/m²")
            a2.metric(
                f"Valor Total ({float(meta.get('area_principal') or 0):.2f} m²)".replace(".", ","),
                fmt_moeda_ptbr(v_tot_med) if v_tot_med > 0 else "—",
            )
            a3.metric(
                "Amplitude IC 80%",
                f"{av_p['amplitude_ic80_pct']:.2f}%".replace(".", ","),
                f"Precisão: {av_p['grau_precisao']}",
                help="NBR 14.653-2 (Tabela 2 — Grau de Precisão): amplitude do intervalo de confiança de 80% ≤30% = Grau III | 30%–40% = Grau II | 40%–50% = Grau I.",
            )
            st.caption(
                f"📏 **Campo de Arbítrio (±15% sobre o Valor Total):** **{fmt_moeda_ptbr(arb_tot_inf)}** a **{fmt_moeda_ptbr(arb_tot_sup)}**  |  "
                f"**Resumo NBR 14.653-2:** Fundamentação (Regressores: **{diag['g_reg']}** · Amostra: **{diag['g_dados']}**) · Precisão (IC 80%: **{av_p['grau_precisao']}**)."
            )

            # ==============================================================
            # ESTIMATIVA DE MERCADO REGIONAL (IMÓVEIS ASSEMELHADOS) VS. CÁLCULO
            # ==============================================================
            st.divider()
            st.subheader("🏘️ Estimativa de Mercado Regional (Imóveis Assemelhados) vs. Cálculo")
            ref_local = estimar_referencia_local_amostra(
                st.session_state["df_pesquisa"], meta, st.session_state.get("av_valores_vars"), st.session_state["ultimo_col_y"]
            )
            chave_mkt = f"{meta.get('cidade')}|{meta.get('bairro')}|{meta.get('tipologia')}|{round(float(meta.get('area_principal') or 0), 1)}"

            # Dispara consulta automática de imóveis assemelhados na região (1x por imóvel avaliando) se tiver API Key
            rodar_mkt_auto = bool(api_key) and bool(str(meta.get("cidade") or "").strip()) and (st.session_state.get("mercado_regional_chave") != chave_mkt)
            c_mk_hdr1, c_mk_hdr2 = st.columns([2.6, 1.4])
            c_mk_hdr1.caption(
                "Comparação direta entre o valor encontrado pela regressão e a **estimativa de mercado em imóveis assemelhados na região** "
                "(imobiliárias/portais web + referência local), para detectar discrepâncias na hora."
            )
            rodar_mkt_btn = c_mk_hdr2.button(
                "🔄 Atualizar Consulta Regional (Web)",
                use_container_width=True,
                key="e5_btn_refresh_mkt",
            )

            if rodar_mkt_auto or rodar_mkt_btn:
                if not api_key:
                    st.warning("Informe sua Chave API Gemini na barra lateral (ou conecte o Drive da empresa) para consultar anúncios assemelhados na web.")
                else:
                    with st.status("🌐 Consultando imóveis assemelhados na região para estimar o valor de mercado...", expanded=False) as st_mkt:
                        try:
                            res_mkt = estimar_valor_mercado_regional_web(
                                api_key=api_key,
                                meta=meta,
                                av_valores=st.session_state.get("av_valores_vars"),
                            )
                            st.session_state["mercado_regional_res"] = res_mkt
                            st.session_state["mercado_regional_chave"] = chave_mkt
                            st_mkt.update(label="✅ Estimativa de mercado regional atualizada!", state="complete", expanded=False)
                        except Exception as exc_mkt:
                            st_mkt.update(label=f"⚠️ Consulta web indisponível ({exc_mkt}) — usando referência local.", state="error", expanded=False)

            mkt_web = st.session_state.get("mercado_regional_res")
            usar_web_mkt = bool(mkt_web and mkt_web.get("sucesso") and float(mkt_web.get("valor_total_medio") or 0) > 0)

            if usar_web_mkt:
                v_mkt_tot = float(mkt_web["valor_total_medio"])
                vu_mkt = float(mkt_web["vu_medio"])
                v_mkt_min = float(mkt_web.get("valor_total_min") or 0.0)
                v_mkt_max = float(mkt_web.get("valor_total_max") or 0.0)
                fonte_mkt_lbl = "Consulta Web (Imóveis Assemelhados)"
            elif ref_local and float(ref_local.get("valor_total_medio") or 0) > 0:
                v_mkt_tot = float(ref_local["valor_total_medio"])
                vu_mkt = float(ref_local["vu_medio"])
                v_mkt_min = float(ref_local.get("valor_total_min") or 0.0)
                v_mkt_max = float(ref_local.get("valor_total_max") or 0.0)
                fonte_mkt_lbl = ref_local["fonte"]
            else:
                v_mkt_tot = 0.0
                vu_mkt = 0.0
                v_mkt_min = 0.0
                v_mkt_max = 0.0
                fonte_mkt_lbl = ""

            if v_mkt_tot > 0 and v_tot_med > 0:
                disc_rs = v_tot_med - v_mkt_tot
                disc_pct = (disc_rs / v_mkt_tot) * 100.0

                mc1, mc2, mc3, mc4 = st.columns(4)
                mc1.metric(
                    "📌 Estimativa de Mercado (Região)",
                    fmt_moeda_ptbr(v_mkt_tot),
                    f"{fmt_moeda_ptbr(vu_mkt)}/m²",
                )
                mc2.metric(
                    "🧮 Valor do Cálculo (Modelo)",
                    fmt_moeda_ptbr(v_tot_med),
                    f"{fmt_moeda_ptbr(vu_med)}/m²",
                )
                mc3.metric(
                    "⚖️ Discrepância (Cálculo vs. Mercado)",
                    f"{disc_pct:+.1f}%".replace(".", ","),
                    fmt_moeda_ptbr(disc_rs),
                )
                mc4.metric(
                    "📊 Faixa de Mercado Regional",
                    f"{fmt_moeda_ptbr(v_mkt_min)}" if v_mkt_min > 0 else "—",
                    f"até {fmt_moeda_ptbr(v_mkt_max)}" if v_mkt_max > 0 else fonte_mkt_lbl,
                )

                if abs(disc_pct) <= 12.0:
                    st.success(
                        f"✅ **CÁLCULO COERENTE COM O MERCADO REGIONAL ({fonte_mkt_lbl}):** "
                        f"o valor estatístico ({fmt_moeda_ptbr(v_tot_med)}) está a apenas **{disc_pct:+.1f}%** da estimativa de mercado ({fmt_moeda_ptbr(v_mkt_tot)})."
                    )
                elif abs(disc_pct) <= 20.0:
                    st.warning(
                        f"⚠️ **ATENÇÃO — DIVERGÊNCIA MODERADA ({disc_pct:+.1f}%):** "
                        f"o cálculo ({fmt_moeda_ptbr(v_tot_med)}) difere em **{fmt_moeda_ptbr(disc_rs)}** da estimativa de mercado regional ({fmt_moeda_ptbr(v_mkt_tot)}). "
                        "Confira os parâmetros do imóvel avaliando acima (padrão, conservação, setor, relação terreno/construção) ou avalie o campo de arbítrio (±15%)."
                    )
                else:
                    st.error(
                        f"🚨 **ALERTA DE DISCREPÂNCIA CRÍTICA ({disc_pct:+.1f}% / {fmt_moeda_ptbr(disc_rs)}):** "
                        f"o valor do cálculo ({fmt_moeda_ptbr(v_tot_med)}) está MUITO distante da estimativa de mercado regional ({fmt_moeda_ptbr(v_mkt_tot)})! "
                        "NÃO entregue sem revisar: verifique se há extrapolação nas variáveis do avaliando, transformação instável (ex.: `1/y`), erro de unidade/área ou amostras fora do padrão."
                    )

                # Atalho direto na Etapa 5: Busca de Valor pelo Valor de Mercado Regional (dentro da NBR)
                if abs(disc_pct) > 10.0 and vu_mkt > 0:
                    if st.button(
                        f"🎯 Re-otimizar (Auto-Simulações + Busca de Valor) buscando {fmt_moeda_ptbr(v_mkt_tot)} dentro da NBR",
                        type="primary" if abs(disc_pct) > 15.0 else "secondary",
                        use_container_width=True,
                        key="e5_btn_busca_valor_mkt",
                    ):
                        df_b5 = st.session_state["df_pesquisa"].copy()
                        if "Habilitado" in df_b5.columns and st.session_state.get("wiz_modo_ast_e4", "").startswith("🔒"):
                            df_b5 = df_b5[_parse_bool_habilitado(df_b5["Habilitado"])].copy()
                        vars_c5 = [
                            c for c in df_b5.columns
                            if not any(k in c.upper() for k in IGNORA_COLUNAS_VAR)
                            and _normalizar_num_ptbr(df_b5[c]).notna().sum() >= 3
                            and _normalizar_num_ptbr(df_b5[c]).nunique() >= 2
                        ]
                        for c_n in vars_c5 + [st.session_state["ultimo_col_y"]]:
                            df_b5[c_n] = _normalizar_num_ptbr(df_b5[c_n])
                        with st.spinner(f"Buscando melhor modelo dentro da NBR 14.653-2 mais próximo de {fmt_moeda_ptbr(v_mkt_tot)}..."):
                            top_bv, diag_bv = otimizar_modelos_nbr(
                                df_trab=df_b5,
                                vars_candidatas=vars_c5,
                                col_y=st.session_state["ultimo_col_y"],
                                dados_ia=st.session_state["dados_rascunho_ia"],
                                meta=meta,
                                modo_sw=modo_sw,
                                min_vars=min(2, len(vars_c5)),
                                max_vars=min(5, len(vars_c5)),
                                permitir_desabilitar_dados=True,
                                max_dados_desab=min(14, max(4, int(len(df_b5) * 0.30))),
                                sig_limite=9.9,
                                exigir_var_terreno=eh_casa_e5,
                                vu_ref_mercado=vu_mkt,
                                modo_busca_valor=True,
                                tolerancia_alvo_pct=15.0,
                            )
                        if top_bv:
                            mel_bv = top_bv[0]
                            st.session_state["vars_selecionadas"] = list(mel_bv["vars"])
                            st.session_state["wiz_vars_manuais_sel"] = list(mel_bv["vars"])
                            st.session_state["av_valores_vars"] = dict(mel_bv["av_valores"])
                            st.session_state["ultimo_resultado"] = mel_bv["res"]
                            st.session_state["ultimo_df_trab"] = mel_bv["df_trab_usado"].copy()
                            st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(mel_bv["outliers_desabilitados"])
                            st.session_state["sugestoes_modelos_nbr"] = top_bv
                            st.session_state["diag_otimizacao_nbr"] = diag_bv
                            st.session_state["calculo_salvo_drive"] = False
                            st.session_state["info_salvamento_drive"] = ""
                            st.session_state["aderencia_web_res"] = None
                            st.rerun()
                        else:
                            st.error(
                                f"🚨 **Novos dados necessários:** {diag_bv.get('motivo_alerta', 'Nenhum modelo dentro da NBR convergiu para o valor de mercado.')} "
                                "Volte na Etapa 3 para adicionar mais amostras comparáveis."
                            )

                if usar_web_mkt:
                    with st.expander(f"🔎 Ver imóveis assemelhados consultados na região ({len(mkt_web.get('assemelhados') or [])} registros)", expanded=False):
                        if mkt_web.get("resumo_tecnico"):
                            st.info(mkt_web["resumo_tecnico"])
                        if mkt_web.get("assemelhados"):
                            st.dataframe(pd.DataFrame(mkt_web["assemelhados"]), use_container_width=True, hide_index=True)
                        if ref_local:
                            st.caption(
                                f"📊 Referência cruzada da própria base ({ref_local['n_comp']} mais próximos): "
                                f"**{fmt_moeda_ptbr(ref_local['valor_total_medio'])}** ({fmt_moeda_ptbr(ref_local['vu_medio'])}/m²)."
                            )
                        if mkt_web.get("fontes"):
                            st.markdown("**🔗 Fontes consultadas:**")
                            for fw in mkt_web["fontes"]:
                                st.markdown(f"- [{fw['titulo']}]({fw['url']})")

            # Quadro Completo de Aderência Compra & Venda vs. Cálculo + Justificativa com Pesquisa Web
            v_cv = float(meta.get("valor_compra_venda", 0.0))
            v_fin = float(meta.get("valor_financiado", 0.0))
            if v_cv > 0 and v_tot_med > 0:
                desvio_rs = v_cv - v_tot_med
                desvio_pct = (desvio_rs / v_tot_med) * 100.0
                area_av = float(meta.get("area_principal") or 1.0)
                vu_cv = v_cv / area_av if area_av > 0 else 0.0

                st.divider()
                st.subheader("⚖️ Aderência: Valor de Compra & Venda vs. Valor do Cálculo")
                ad1, ad2, ad3, ad4 = st.columns(4)
                ad1.metric("Valor Total Compra & Venda", fmt_moeda_ptbr(v_cv), f"{fmt_moeda_ptbr(vu_cv)}/m²")
                ad2.metric("Valor Total do Cálculo", fmt_moeda_ptbr(v_tot_med), f"{fmt_moeda_ptbr(vu_med)}/m²")
                ad3.metric("Diferença (C&V − Cálculo)", fmt_moeda_ptbr(desvio_rs), f"{desvio_pct:+.1f}%".replace(".", ","))
                ad4.metric(
                    "Valor a Financiar",
                    fmt_moeda_ptbr(v_fin) if v_fin > 0 else "Não informado",
                    f"{(v_fin / v_tot_med * 100):.1f}% do cálculo" if (v_fin > 0 and v_tot_med > 0) else "—",
                )

                if abs(desvio_pct) <= 15:
                    st.success(
                        f"✅ **Aderente ao Campo de Arbítrio (±15%):** Compra & Venda ({fmt_moeda_ptbr(v_cv)}) está a **{desvio_pct:+.1f}%** "
                        f"do Valor do Cálculo ({fmt_moeda_ptbr(v_tot_med)})."
                    )
                elif abs(desvio_pct) <= 25:
                    st.warning(
                        f"⚠️ **Levemente fora do Campo de Arbítrio (±15%):** Compra & Venda ({fmt_moeda_ptbr(v_cv)}) está **{desvio_pct:+.1f}%** "
                        f"({fmt_moeda_ptbr(desvio_rs)}) em relação ao Valor do Cálculo ({fmt_moeda_ptbr(v_tot_med)}). Recomenda-se justificar com pesquisa de mercado abaixo."
                    )
                else:
                    st.error(
                        f"🚨 **Fora da faixa de aderência:** Compra & Venda ({fmt_moeda_ptbr(v_cv)}) apresenta diferença de **{desvio_pct:+.1f}%** "
                        f"({fmt_moeda_ptbr(desvio_rs)}) em relação ao Valor do Cálculo ({fmt_moeda_ptbr(v_tot_med)}). "
                        "Confira a análise com anúncios semelhantes na região abaixo."
                    )

                # Pesquisa automática na web (quando fora da faixa >15% e chave ativa) ou sob demanda pelo botão
                chave_ad = f"{round(v_cv, 2)}|{round(v_tot_med, 2)}|{meta.get('cidade')}|{meta.get('bairro')}|{meta.get('area_principal')}"
                rodar_ad_auto = (abs(desvio_pct) > 15.0) and bool(api_key) and (st.session_state.get("aderencia_web_chave") != chave_ad)
                rodar_ad_btn = st.button(
                    "🌐 Pesquisar Anúncios Semelhantes na Região e Gerar Justificativa Fundamentada",
                    type="primary" if st.session_state.get("aderencia_web_res") is None else "secondary",
                    use_container_width=True,
                )
                if rodar_ad_auto or rodar_ad_btn:
                    if not api_key:
                        st.warning("Conecte o Drive da empresa (ou informe sua Chave API Gemini na barra lateral) para rodar a pesquisa web de aderência.")
                    else:
                        with st.status("🌐 Pesquisando anúncios semelhantes na região para fundamentar a aderência de valor...", expanded=True) as st_ad:
                            st.write(
                                f"🔎 Comparando **{meta.get('tipologia')} de {area_av:.2f} m²** em **{meta.get('bairro')} — {meta.get('cidade')}** "
                                f"(C&V {fmt_moeda_ptbr(v_cv)} vs. Cálculo {fmt_moeda_ptbr(v_tot_med)}) com anúncios ativos..."
                            )
                            res_ad = analisar_aderencia_mercado_web(
                                api_key=api_key,
                                meta=meta,
                                valor_calculo=v_tot_med,
                                vu_calculo=vu_med,
                                valor_compra_venda=v_cv,
                                valor_financiado=v_fin,
                                arbitrio_inf=arb_tot_inf,
                                arbitrio_sup=arb_tot_sup,
                                av_valores=st.session_state.get("av_valores_vars"),
                            )
                            st.session_state["aderencia_web_res"] = res_ad
                            st.session_state["aderencia_web_chave"] = chave_ad
                            st_ad.update(label="✅ Justificativa de aderência fundamentada com pesquisa web pronta!", state="complete", expanded=False)

                if st.session_state.get("aderencia_web_res"):
                    res_ad = st.session_state["aderencia_web_res"]
                    with st.expander("📑 Justificativa Técnica de Aderência com Pesquisa de Mercado na Web", expanded=True):
                        if res_ad.get("aviso"):
                            st.warning(res_ad["aviso"])
                        st.markdown(res_ad.get("texto_md", ""))
                        if res_ad.get("fontes"):
                            st.markdown("**🔗 Fontes consultadas na pesquisa web:**")
                            for fw in res_ad["fontes"]:
                                st.markdown(f"- [{fw['titulo']}]({fw['url']})")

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
                    "Parâmetro Avaliando": _explicar_indice_variavel(v, float(av_vals_map[v])) if (v in av_vals_map and av_vals_map[v] is not None) else "—",
                    "Transformação": venc["transf_x"][v],
                    "Coeficiente (β)": round(float(venc["model"].params[v]), 6),
                    "Significância (%)": round(venc["pvals_pct"][v], 2),
                    "Status Sig.": "🔴 >29,9% (Fora NBR)" if float(venc["pvals_pct"][v]) > 29.9 else ("🟡 >9,9% (Atenção)" if float(venc["pvals_pct"][v]) > 9.9 else "🟢 ≤9,9% (Grau III)"),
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

        # Kit Visual de Replicação Rápida para SisReN / SisDEA (Auditoria CAIXA)
        df_colar_rep, df_aud_rep = montar_auditoria_replicacao(
            df_base_completa=st.session_state["df_pesquisa"],
            df_trab=st.session_state["ultimo_df_trab"],
            res=res,
            col_y=st.session_state["ultimo_col_y"],
        )
        n_hab_rep = int((df_aud_rep["Status_SisReN_SisDEA"] == "HABILITADO").sum())
        n_des_rep = int((df_aud_rep["Status_SisReN_SisDEA"] == "DESABILITADO").sum())

        with st.expander(
            f"📋 Kit de Replicação no {modo_sw} (Auditoria) — {n_hab_rep} Habilitados | {n_des_rep} Desabilitados",
            expanded=True,
        ):
            st.caption(
                f"Use este espelho (e o Excel completo abaixo) para replicar o cálculo no **{modo_sw}** em 2 minutos e gerar o arquivo oficial `.ren`/`.dea` para auditoria."
            )
            r_c1, r_c2, r_c3, r_c4 = st.columns(4)
            r_c1.metric("Dados Habilitados", n_hab_rep)
            r_c2.metric("Dados Desabilitados", n_des_rep)
            r_c3.metric("Transf. Dependente (Y)", venc.get("transf_y", "y"))
            r_c4.metric("Intercepto (β₀)", f"{float(venc['model'].params['const']):.6f}")

            st.markdown(f"**1. Variáveis, Transformações e Valores do Avaliando para configurar no {modo_sw}:**")
            tab_rep_vars = [
                {
                    "Papel": "Dependente (Y)",
                    "Variável": st.session_state["ultimo_col_y"],
                    "Tipo": "Quantitativa",
                    "Transformação": venc.get("transf_y", "y"),
                    "Valor no Avaliando": f"R$ {av_p['vu_mediana']:,.2f}/m²" if av_p else "—",
                }
            ]
            for v in res["vars_ativas"]:
                tab_rep_vars.append({
                    "Papel": "Independente (X)",
                    "Variável": v,
                    "Tipo": _tipo_variavel_sisren_dea(v),
                    "Transformação": venc["transf_x"].get(v, "x"),
                    "Valor no Avaliando": st.session_state["av_valores_vars"].get(v, ""),
                })
            st.dataframe(pd.DataFrame(tab_rep_vars), use_container_width=True, hide_index=True)

            st.markdown("**2. Mapa de Dados Habilitados vs. Desabilitados:**")
            filtro_aud = st.radio(
                "Exibir:",
                ["Todos os dados", f"Apenas Desabilitados ({n_des_rep})", f"Apenas Habilitados ({n_hab_rep})"],
                horizontal=True,
                key="wiz_filtro_aud",
            )
            if "Desabilitados" in filtro_aud:
                df_show_aud = df_aud_rep[df_aud_rep["Status_SisReN_SisDEA"] == "DESABILITADO"]
            elif "Habilitados" in filtro_aud:
                df_show_aud = df_aud_rep[df_aud_rep["Status_SisReN_SisDEA"] == "HABILITADO"]
            else:
                df_show_aud = df_aud_rep
            st.dataframe(df_show_aud, use_container_width=True, hide_index=True)

        # Geração automática da planilha exclusiva do laudo (Pacote Completo de Replicação nomeado com o endereço)
        nome_arq_laudo = f"{_sanitizar_nome_arquivo(meta.get('endereco') or meta.get('bairro') or 'Calculo_Laudo')}.xlsx"
        xlsx_laudo_dedicado = gerar_excel_calculo_laudo(
            df_origem=st.session_state["ultimo_df_trab"],
            res=res,
            col_y=st.session_state["ultimo_col_y"],
            meta=meta,
            av_valores=st.session_state["av_valores_vars"],
            eq_laudo=eq_laudo,
            modo_sw=modo_sw,
            df_base_completa=st.session_state["df_pesquisa"],
        )

        # ==============================================================
        # FINALIZAÇÃO MANUAL DO CÁLCULO (SÓ GRAVA NO DRIVE QUANDO CLICAR)
        # ==============================================================
        st.divider()
        st.subheader("🏁 Finalizar Cálculo e Salvar Versão Oficial no Google Drive")
        service_save, err_save_drv = obter_servico_drive()

        if st.session_state.get("calculo_salvo_drive") and st.session_state.get("info_salvamento_drive"):
            st.success(st.session_state["info_salvamento_drive"])
        else:
            st.info(
                "📝 **Modo rascunho (ainda não gravado no Drive):** você pode testar quantas combinações de variáveis e dados quiser sem gerar versões extras. "
                "Quando este for o **cálculo final**, clique no botão abaixo para gravar o Excel do laudo na pasta e registrar o dado do último cálculo na Planilha-Mãe."
            )

        if service_save is None:
            st.caption(f"☁️ Google Drive não conectado no momento ({err_save_drv}). Você ainda pode baixar as planilhas manualmente abaixo.")
        else:
            gravar_ultimo_calc = st.checkbox(
                "Incluir também o imóvel avaliado como dado do 'Último Cálculo' na Planilha-Mãe",
                value=True,
                key="e5_chk_gravar_ultimo",
            )
            lbl_btn_fin = (
                "🔄 Atualizar Versão Final Salva no Drive"
                if st.session_state.get("calculo_salvo_drive")
                else "✅ Finalizar Cálculo e Salvar no Drive (Excel na Pasta + Último Cálculo)"
            )
            if st.button(lbl_btn_fin, type="primary", use_container_width=True, key="e5_btn_finalizar_drive"):
                with st.spinner("Gravando planilha oficial do laudo e atualizando a Planilha-Mãe no Google Drive..."):
                    try:
                        _, _, calculos_id, nome_cid_drv = drive_garantir_arvore_cidade(
                            service_save,
                            meta.get("cidade") or "Geral",
                            tipologia=meta.get("tipologia") or "Casa",
                            regiao=meta.get("regiao") or "",
                            bairro=meta.get("bairro") or "",
                        )
                        _, ac_laudo = drive_salvar_bytes(service_save, calculos_id, nome_arq_laudo, xlsx_laudo_dedicado)

                        msg_mae_fin = ""
                        if gravar_ultimo_calc:
                            df_feed = st.session_state["df_pesquisa"].copy()
                            # Se a base ativa foi mesclada de várias cidades, filtra só a cidade do avaliando p/ não contaminar a Planilha-Mãe individual
                            if st.session_state.get("base_mesclada_cidades") and "Cidade" in df_feed.columns and meta.get("cidade"):
                                cid_alvo_n = _norm_cidade_setor(meta.get("cidade"))
                                df_feed = df_feed[df_feed["Cidade"].apply(_norm_cidade_setor) == cid_alvo_n].copy()
                            if av_p and meta.get("endereco"):
                                linha_av = {
                                    "Habilitado": True,
                                    "Endereço": meta.get("endereco", ""),
                                    "Complemento": meta.get("tipologia", ""),
                                    "Bairro": meta.get("bairro", ""),
                                    "Informante": "Último Cálculo AvaliaPro",
                                    "Telefone": "",
                                    st.session_state["ultimo_col_y"]: round(float(av_p["vu_mediana"]), 2),
                                }
                                for v_k, v_val in st.session_state["av_valores_vars"].items():
                                    if v_k != "AREA_PRINCIPAL":
                                        linha_av[v_k] = v_val
                                df_feed = mesclar_sem_duplicatas(df_feed, pd.DataFrame([linha_av]))

                            nm_mae, _, tot_mae, ac_mae = drive_alimentar_planilha_mae(
                                service_save,
                                meta.get("cidade") or "Geral",
                                meta["tipologia"],
                                df_feed,
                                origem_tag="Último Cálculo",
                                regiao=meta.get("regiao") or "",
                                bairro=meta.get("bairro") or "",
                            )
                            msg_mae_fin = f"  \n• Planilha-Mãe alimentada com o Último Cálculo: `{PASTA_DRIVE_PADRAO}/{nome_cid_drv}/{nm_mae}` ({ac_mae} — **{tot_mae}** amostras)"

                        st.session_state["calculo_salvo_drive"] = True
                        st.session_state["info_salvamento_drive"] = (
                            f"✅ **Cálculo finalizado e salvo no Google Drive:**  \n"
                            f"• Planilha do laudo: `{PASTA_DRIVE_PADRAO}/{nome_cid_drv}/{PASTA_CALCULOS_LAUDOS}/{nome_arq_laudo}` ({ac_laudo})"
                            + msg_mae_fin
                        )
                        st.rerun()
                    except Exception as exc_drv:
                        st.error(f"Não foi possível salvar no Drive: {exc_drv}")

        # Downloads e Salvamento
        st.divider()
        st.subheader("⬇️ Exportar Planilhas")
        c_e1, c_e2, c_e3 = st.columns(3)

        c_e1.download_button(
            f"⬇️ Kit Replicação {modo_sw} ({nome_arq_laudo})",
            data=xlsx_laudo_dedicado,
            file_name=nome_arq_laudo,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

        xlsx_sisren = gerar_excel_padrao_sisren(
            st.session_state["ultimo_df_trab"],
            res["vars_ativas"],
            st.session_state["ultimo_col_y"],
        )
        c_e2.download_button(
            "⬇️ Tabela Limpa Padrão SisReN (.xlsx)",
            data=xlsx_sisren,
            file_name=f"Padrao_SisReN_{_sanitizar_nome_arquivo(meta.get('cidade') or 'Modelo')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        buf_mae = io.BytesIO()
        st.session_state["df_pesquisa"].to_excel(buf_mae, index=False)
        c_e3.download_button(
            "💾 Baixar Planilha-Mãe Atualizada (.xlsx)",
            data=buf_mae.getvalue(),
            file_name=f"Planilha_Mae_{_sanitizar_nome_arquivo(meta.get('cidade') or 'Base')}_{meta['tipologia']}.xlsx",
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


# ==============================================================================
# MÓDULO DEDICADO — REVISÃO / CONTESTAÇÃO IMPARCIAL DE VALOR
# ==============================================================================
elif st.session_state["etapa"] == "revisao":
    st.header("⚖️ Revisão / Contestação de Valor — Auditoria Imparcial")
    st.caption(
        "Análise técnica sem viés (ABNT NBR 14.653-2 + varredura independente na internet em imobiliárias, portais e referências). "
        "Apenas o **Laudo** e o **Valor Pleiteado pelo Cliente** são obrigatórios."
    )

    # BLOCO 1: OBRIGATÓRIOS
    st.subheader("1️⃣ Itens Obrigatórios")
    ob1, ob2 = st.columns([1.3, 1])
    with ob1:
        rev_laudo_pdf = st.file_uploader(
            "📄 Laudo Original emitido (PDF) *",
            type=["pdf"],
            key="rev_up_laudo",
        )
    with ob2:
        pleit_txt = st.text_input(
            "💰 Valor Pleiteado pelo Cliente (R$) *",
            value=st.session_state.get("rev_valor_pleiteado_txt", ""),
            placeholder="Ex.: 480.000,00 (pode colar direto)",
            key="rev_in_pleiteado",
        )
        st.session_state["rev_valor_pleiteado_txt"] = pleit_txt
        v_pleit, pleit_ok = parse_moeda_ptbr(pleit_txt)
        st.session_state["rev_valor_pleiteado"] = v_pleit
        if pleit_txt.strip():
            if pleit_ok and v_pleit > 0:
                st.caption(f"✅ Valor pleiteado lido: **{fmt_moeda_ptbr(v_pleit)}**")
            elif not pleit_ok:
                st.error("⚠️ Não consegui interpretar este valor. Ex.: `480.000,00`")

    st.divider()
    # BLOCO 2: OPCIONAIS DO CLIENTE E DO CÁLCULO
    st.subheader("2️⃣ Materiais Complementares (Todos Opcionais)")
    op_c1, op_c2 = st.columns(2)

    with op_c1:
        st.markdown("**🗣️ Argumentos e Amostras do Cliente**")
        rev_txt_cliente = st.text_area(
            "Texto do cliente / Justificativa da contestação (opcional)",
            height=120,
            placeholder="Cole aqui o texto, e-mail ou justificativa enviada pelo cliente...",
            key="rev_txt_cli",
        )
        rev_carta_arq = st.file_uploader(
            "Carta de contestação em PDF ou TXT (opcional)",
            type=["pdf", "txt"],
            key="rev_carta_cli",
        )
        rev_links_cliente = st.text_area(
            "Amostras e links de anúncios enviados pelo cliente (opcional)",
            height=110,
            placeholder="Cole aqui links de anúncios (ZAP, VivaReal, OLX, imobiliárias) ou dados de amostras que o cliente mandou...",
            key="rev_links_cli",
        )
        rev_fotos_cliente = st.file_uploader(
            "Prints ou fotos enviadas pelo cliente (opcional)",
            type=["png", "jpg", "jpeg", "webp"],
            accept_multiple_files=True,
            key="rev_fotos_cli",
        )

    with op_c2:
        st.markdown("**📐 Cálculo Original (AvaliaPro, SisReN ou SisDEA)**")
        rev_excel_calc = st.file_uploader(
            "Excel do cálculo (.xlsx / .csv — opcional, ex.: criado pelo AvaliaPro)",
            type=["xlsx", "xls", "csv"],
            key="rev_xlsx_calc",
        )
        rev_arqs_sis = st.file_uploader(
            "Arquivos do SisReN / SisDEA (.ren, .dea, gráficos, tabelas, relatórios PDF/PNG — opcional)",
            type=["ren", "dea", "pdf", "png", "jpg", "jpeg", "txt", "csv", "xlsx"],
            accept_multiple_files=True,
            key="rev_arqs_sisren_dea",
            help="Você pode subir vários arquivos juntos: .ren, .dea, gráficos de aderência/resíduos, relatório estatístico ou tabela de amostras.",
        )
        st.info(
            "🌐 **Garantia de Imparcialidade:** Mesmo que os dados do cliente estejam incompletos ou inadequados (ou que você não envie nenhum anexo opcional), "
            "o robô fará uma varredura ativa na internet (imobiliárias, portais e referências de mercado) para avaliar se o pedido procede ou não."
        )

    st.divider()
    bt_voltar_rev, bt_rodar_rev = st.columns([1, 2.5])
    if bt_voltar_rev.button("⬅️ Voltar ao Início", use_container_width=True):
        st.session_state["etapa"] = 0
        st.rerun()

    if bt_rodar_rev.button("⚖️ ANALISAR CONTESTAÇÃO (IMPARCIAL + VARREDURA WEB)", type="primary", use_container_width=True):
        if not api_key:
            st.warning("Informe sua Chave API Gemini na barra lateral esquerda.")
        elif rev_laudo_pdf is None:
            st.error("Envie o **Laudo Original (PDF)** — é um dos 2 itens obrigatórios.")
        elif not pleit_ok or v_pleit <= 0:
            st.error("Informe um **Valor Pleiteado pelo Cliente** válido — é um dos 2 itens obrigatórios.")
        else:
            with st.spinner("Auditando laudo, verificando cálculo, analisando amostras do cliente e fazendo varredura na internet..."):
                resumos_calc = []
                midias_calc = []
                df_calc_encontrado = None

                if rev_excel_calc is not None:
                    r_x, df_x, m_x = _resumir_arquivo_calculo(rev_excel_calc.name, rev_excel_calc.read())
                    if r_x:
                        resumos_calc.append(r_x)
                    if df_x is not None:
                        df_calc_encontrado = df_x
                    if m_x:
                        midias_calc.append(m_x)

                for arq_s in (rev_arqs_sis or []):
                    r_s, df_s, m_s = _resumir_arquivo_calculo(arq_s.name, arq_s.read())
                    if r_s:
                        resumos_calc.append(r_s)
                    if df_s is not None and df_calc_encontrado is None:
                        df_calc_encontrado = df_s
                    if m_s:
                        midias_calc.append(m_s)

                fotos_cli_list = [(f.read(), f.type or "image/jpeg") for f in (rev_fotos_cliente or [])]
                carta_bytes = rev_carta_arq.read() if rev_carta_arq is not None else None
                carta_nome = rev_carta_arq.name if rev_carta_arq is not None else ""

                try:
                    res_rev = analisar_revisao_imparcial(
                        api_key=api_key,
                        laudo_bytes=rev_laudo_pdf.read(),
                        laudo_nome=rev_laudo_pdf.name,
                        valor_pleiteado=v_pleit,
                        texto_cliente=rev_txt_cliente,
                        carta_cliente_bytes=carta_bytes,
                        carta_cliente_nome=carta_nome,
                        links_amostras_cliente=rev_links_cliente,
                        fotos_cliente=fotos_cli_list,
                        resumos_calculo=resumos_calc,
                        midias_calculo=midias_calc,
                    )
                    st.session_state["rev_resultado"] = res_rev
                    st.session_state["rev_df_calculo"] = df_calc_encontrado
                except Exception as exc_rev:
                    st.error(f"Erro ao executar análise de revisão: {exc_rev}")

    # EXIBIÇÃO DO RESULTADO DA REVISÃO
    if st.session_state.get("rev_resultado"):
        res_rev = st.session_state["rev_resultado"]
        d_json = res_rev.get("dados_json") or {}
        veredito = str(d_json.get("veredito", "")).upper().strip()
        v_pleit_res = float(st.session_state.get("rev_valor_pleiteado", 0.0))
        v_laudo_orig = float(d_json.get("valor_laudo_original") or 0.0)

        st.divider()
        if "PARCIALMENTE" in veredito:
            st.warning("### ⚠️ VEREDITO IMPARCIAL: PEDIDO PARCIALMENTE PROCEDENTE")
        elif "IMPROCEDENTE" in veredito:
            st.error("### ❌ VEREDITO IMPARCIAL: PEDIDO IMPROCEDENTE")
        elif "PROCEDENTE" in veredito:
            st.success("### ✅ VEREDITO IMPARCIAL: PEDIDO PROCEDENTE")
        else:
            st.info("### ⚖️ PARECER TÉCNICO DE REVISÃO CONCLUÍDO")

        if res_rev.get("aviso_web"):
            st.warning(res_rev["aviso_web"])

        # Métricas comparativas
        rm1, rm2, rm3 = st.columns(3)
        rm1.metric("Valor do Laudo Original", fmt_moeda_ptbr(v_laudo_orig) if v_laudo_orig > 0 else "Ver parecer")
        rm2.metric("Valor Pleiteado pelo Cliente", fmt_moeda_ptbr(v_pleit_res))
        if v_laudo_orig > 0 and v_pleit_res > 0:
            dif_pct = ((v_pleit_res - v_laudo_orig) / v_laudo_orig) * 100.0
            rm3.metric("Diferença Pleiteada", f"{dif_pct:+.1f}%", fmt_moeda_ptbr(v_pleit_res - v_laudo_orig))
        else:
            v_min = float(d_json.get("valor_mercado_estimado_min") or 0.0)
            v_max = float(d_json.get("valor_mercado_estimado_max") or 0.0)
            if v_min > 0 and v_max > 0:
                rm3.metric("Faixa de Mercado (Varredura)", f"{fmt_moeda_ptbr(v_min)} – {fmt_moeda_ptbr(v_max)}")
            else:
                rm3.metric("Varredura Web", "Ativa" if res_rev.get("usou_web") else "Offline")

        # Parecer técnico completo
        st.markdown(res_rev.get("parecer_md", ""))

        # Fontes reais consultadas na web
        fontes_web = res_rev.get("fontes_web") or []
        if fontes_web:
            with st.expander(f"🌐 Fontes consultadas na varredura web ({len(fontes_web)} links)", expanded=False):
                for fw in fontes_web:
                    st.markdown(f"- [{fw['titulo']}]({fw['url']})")

        # Download do parecer em texto
        st.download_button(
            "⬇️ Baixar Parecer Técnico da Revisão (.txt)",
            data=res_rev.get("parecer_md", "").encode("utf-8"),
            file_name=f"Parecer_Revisao_{_sanitizar_nome_arquivo((d_json.get('imovel') or {}).get('endereco') or 'Laudo')}.txt",
            mime="text/plain",
        )

        # Pergunta para rodar novo cálculo quando PROCEDENTE ou PARCIALMENTE PROCEDENTE (e opção manual sempre disponível)
        eh_procedente = ("PROCEDENTE" in veredito) and ("IMPROCEDENTE" not in veredito)
        st.divider()
        if eh_procedente:
            st.success(
                "💡 **Deseja rodar um novo cálculo agora usando os dados enviados pelo cliente e os novos dados encontrados na varredura web?**"
            )
            lbl_novo_calc = "🚀 Sim, rodar Novo Cálculo com os Dados da Revisão"
            tipo_bt = "primary"
        else:
            st.caption("Mesmo com parecer improcedente, você pode abrir uma nova simulação com os dados apurados caso queira fazer uma contraprova:")
            lbl_novo_calc = "🔄 Abrir Simulação de Contraprova com os Dados da Revisão"
            tipo_bt = "secondary"

        if st.button(lbl_novo_calc, type=tipo_bt, use_container_width=True):
            imv = d_json.get("imovel") or {}
            resetar_novo_calculo()
            meta = st.session_state["avaliando_meta"]
            meta["endereco"] = str(imv.get("endereco") or "")
            meta["cidade"] = str(imv.get("cidade") or "")
            meta["bairro"] = str(imv.get("bairro") or "")
            tip_raw = str(imv.get("tipologia") or "Casa").lower()
            if "apto" in tip_raw or "apart" in tip_raw:
                meta["tipologia"] = "Apto"
            elif "lote" in tip_raw or "terr" in tip_raw:
                meta["tipologia"] = "Lote"
            elif "comerc" in tip_raw or "sala" in tip_raw or "loja" in tip_raw:
                meta["tipologia"] = "Comercial"
            else:
                meta["tipologia"] = "Casa"
            try:
                ar_imv = float(str(imv.get("area_principal") or 100.0).replace(",", "."))
                if ar_imv > 0:
                    meta["area_principal"] = ar_imv
            except Exception:
                pass
            meta["valor_compra_venda"] = v_pleit_res
            st.session_state["valor_compra_venda_txt"] = fmt_moeda_ptbr(v_pleit_res).replace("R$ ", "")
            st.session_state["modo_avaliando"] = "manual"

            # Monta base unindo cálculo original (se enviado) + amostras sugeridas da revisão (cliente + web)
            amostras_sug = d_json.get("amostras_sugeridas") or []
            df_sug = pd.DataFrame(amostras_sug) if amostras_sug else None
            df_orig_calc = st.session_state.get("rev_df_calculo")

            if df_orig_calc is not None and df_sug is not None and len(df_sug) > 0:
                df_novo = mesclar_sem_duplicatas(
                    padronizar_para_planilha_mae(df_orig_calc, cidade_default=meta["cidade"], tipologia_default=meta["tipologia"]),
                    padronizar_para_planilha_mae(df_sug, cidade_default=meta["cidade"], tipologia_default=meta["tipologia"]),
                )
                st.session_state["df_pesquisa"] = df_novo
                st.session_state["origem_pesquisa"] = "Revisão (Cálculo Original + Cliente + Varredura Web)"
            elif df_sug is not None and len(df_sug) > 0:
                st.session_state["df_pesquisa"] = padronizar_para_planilha_mae(
                    df_sug, cidade_default=meta["cidade"], tipologia_default=meta["tipologia"]
                )
                st.session_state["origem_pesquisa"] = "Revisão (Amostras do Cliente + Varredura Web)"
            elif df_orig_calc is not None:
                st.session_state["df_pesquisa"] = padronizar_para_planilha_mae(
                    df_orig_calc, cidade_default=meta["cidade"], tipologia_default=meta["tipologia"]
                )
                st.session_state["origem_pesquisa"] = "Revisão (Excel do Cálculo Original)"

            st.session_state["etapa"] = 3
            st.rerun()
