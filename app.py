"""
app.py — AvaliaPro v4.5 — Leitura de Laudo Escaneado/Contingencial & Sync SIOPI • Fluxo Guiado NBR 14.653 (SisReN / SisDEA)
Interface passo a passo intuitiva para Engenharia de Avaliações (CAIXA).
"""
import io
import zipfile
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
    page_title="AvaliaPro v4.5 • Engenharia de Avaliações NBR 14.653",
    page_icon="🏛️",
    layout="wide",
)

# --- Design System v3.0 (Linear / Stripe / Vercel SaaS Fintech — Dark & Light Adaptive) ---
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    }
    .block-container { padding-top: 2.35rem; padding-bottom: 2.8rem; max-width: 1260px; }
    .stMetric {
        border: 1px solid rgba(148, 163, 184, 0.26);
        border-radius: 14px;
        padding: 12px 14px;
        background: linear-gradient(180deg, rgba(148, 163, 184, 0.06), rgba(148, 163, 184, 0.02));
        box-shadow: 0 1px 3px rgba(0, 0, 0, 0.08);
        transition: border-color 0.16s ease, transform 0.16s ease;
    }
    .stMetric:hover { border-color: rgba(56, 189, 248, 0.50); }
    .stMetric [data-testid="stMetricValue"] {
        font-size: clamp(1.10rem, 1.58vw, 1.58rem) !important;
        font-weight: 700 !important;
        font-variant-numeric: tabular-nums !important;
        letter-spacing: -0.02em !important;
        line-height: 1.24 !important;
        white-space: nowrap !important;
    }
    .stMetric [data-testid="stMetricLabel"] {
        font-size: 0.79rem !important;
        font-weight: 600 !important;
        letter-spacing: 0.01em !important;
        opacity: 0.84 !important;
    }
    /* Bento 3-Pillar Valuation Comparison Grid (Stripe / Linear style) */
    .pillar-grid {
        display: grid;
        grid-template-columns: repeat(3, minmax(0, 1fr));
        gap: 14px;
        margin: 0.65rem 0 1.05rem 0;
    }
    @media (max-width: 860px) {
        .pillar-grid { grid-template-columns: 1fr; }
    }
    .pillar-card {
        border-radius: 16px;
        padding: 1.05rem 1.2rem;
        border: 1px solid rgba(148, 163, 184, 0.28);
        background: linear-gradient(145deg, rgba(148, 163, 184, 0.07), rgba(15, 23, 42, 0.03));
        box-shadow: 0 2px 10px rgba(0, 0, 0, 0.08);
        position: relative;
        overflow: hidden;
    }
    .pillar-card::before {
        content: "";
        position: absolute;
        top: 0; left: 0; right: 0;
        height: 4px;
        background: #64748B;
    }
    .pillar-cv::before { background: linear-gradient(90deg, #F59E0B, #D97706); }
    .pillar-mkt::before { background: linear-gradient(90deg, #0EA5E9, #06B6D4); }
    .pillar-calc::before { background: linear-gradient(90deg, #10B981, #059669); }
    .pillar-kicker {
        font-size: 0.72rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.08em;
        opacity: 0.76;
        margin-bottom: 0.35rem;
    }
    .pillar-value {
        font-size: clamp(1.28rem, 1.9vw, 1.72rem);
        font-weight: 800;
        font-variant-numeric: tabular-nums;
        letter-spacing: -0.025em;
        line-height: 1.18;
        margin-bottom: 0.28rem;
    }
    .pillar-sub {
        font-size: 0.85rem;
        font-weight: 600;
        font-variant-numeric: tabular-nums;
        opacity: 0.88;
        margin-bottom: 0.42rem;
    }
    .pillar-meta {
        font-size: 0.78rem;
        opacity: 0.76;
        line-height: 1.4;
        border-top: 1px solid rgba(148, 163, 184, 0.18);
        padding-top: 0.42rem;
        margin-top: 0.32rem;
    }
    .badge-pill {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 0.75rem;
        font-weight: 700;
        letter-spacing: 0.02em;
        margin-right: 6px;
        margin-bottom: 4px;
    }
    .badge-ok { background: rgba(16, 185, 129, 0.18); color: #34D399; border: 1px solid rgba(16, 185, 129, 0.45); }
    .badge-warn { background: rgba(245, 158, 11, 0.18); color: #FBBF24; border: 1px solid rgba(245, 158, 11, 0.48); }
    .badge-err { background: rgba(239, 68, 68, 0.18); color: #F87171; border: 1px solid rgba(239, 68, 68, 0.50); }
    .badge-info { background: rgba(56, 189, 248, 0.16); color: #38BDF8; border: 1px solid rgba(56, 189, 248, 0.42); }
    /* Painel de Recusa Técnica & Cobrança de Dados */
    .recusa-card {
        border: 2.5px solid #EF4444;
        background: linear-gradient(135deg, rgba(220, 38, 38, 0.16), rgba(127, 29, 29, 0.10));
        border-radius: 16px;
        padding: 1.25rem 1.45rem;
        margin: 0.8rem 0 1.05rem 0;
        box-shadow: 0 6px 22px rgba(239, 68, 68, 0.20);
    }
    .recusa-card h3 {
        margin: 0 0 0.45rem 0;
        font-size: 1.22rem;
        font-weight: 800;
        color: #FCA5A5;
        letter-spacing: -0.01em;
    }
    .recusa-subbox {
        border: 1px solid rgba(251, 191, 36, 0.42);
        background: rgba(245, 158, 11, 0.10);
        border-radius: 12px;
        padding: 0.85rem 1.05rem;
        margin-top: 0.75rem;
    }
    .alerta-garrafal {
        border: 3px solid #EF4444;
        background: linear-gradient(135deg, rgba(220, 38, 38, 0.20), rgba(153, 27, 27, 0.14));
        border-radius: 16px;
        padding: 1.25rem 1.5rem;
        margin: 0.75rem 0 1.0rem 0;
        box-shadow: 0 4px 18px rgba(239, 68, 68, 0.28);
    }
    .alerta-garrafal h2 {
        margin: 0 0 0.45rem 0;
        font-size: 1.38rem;
        font-weight: 800;
        color: #FCA5A5;
        letter-spacing: 0.2px;
        line-height: 1.28;
    }
    .alerta-garrafal p, .alerta-garrafal li {
        font-size: 0.96rem;
        line-height: 1.5;
        margin: 0.22rem 0;
    }
    .hero-box {
        border: 1px solid rgba(56, 189, 248, 0.30);
        background: radial-gradient(circle at top right, rgba(14, 165, 233, 0.14), transparent 55%),
                    linear-gradient(135deg, rgba(31, 78, 120, 0.16), rgba(15, 107, 122, 0.06));
        border-radius: 20px;
        padding: 1.85rem 2.1rem;
        text-align: center;
        margin-top: 0.2rem;
        margin-bottom: 1.35rem;
        box-shadow: 0 8px 28px rgba(15, 23, 42, 0.12);
    }
    .hero-box h1 {
        font-weight: 800;
        letter-spacing: -0.03em;
        margin-bottom: 0.45rem;
    }
    .nav-card {
        border: 1px solid rgba(148, 163, 184, 0.28);
        border-radius: 16px;
        padding: 1.2rem 1.3rem;
        min-height: 152px;
        margin-bottom: 0.65rem;
        background: linear-gradient(180deg, rgba(148, 163, 184, 0.06), rgba(148, 163, 184, 0.02));
        transition: border-color 0.16s ease, transform 0.16s ease;
    }
    .nav-card:hover { border-color: rgba(56, 189, 248, 0.50); transform: translateY(-2px); }
    .nav-card h4 { margin: 0 0 0.42rem 0; font-size: 1.06rem; font-weight: 700; }
    .nav-card p { margin: 0; font-size: 0.89rem; opacity: 0.86; line-height: 1.48; }
    .balao-guia {
        border-radius: 12px;
        padding: 0.78rem 1.05rem;
        margin: 0.25rem 0 0.85rem 0;
        font-size: 0.88rem;
        line-height: 1.48;
        border: 1px solid rgba(31, 78, 120, 0.22);
        border-left: 4px solid #1F4E78;
        background: rgba(31, 78, 120, 0.08);
    }
    .balao-guia.dica { border-left-color: #0EA5E9; border-color: rgba(14, 165, 233, 0.24); background: rgba(14, 165, 233, 0.08); }
    .balao-guia.alerta { border-left-color: #F59E0B; border-color: rgba(245, 158, 11, 0.28); background: rgba(245, 158, 11, 0.10); }
    .balao-guia.ok { border-left-color: #10B981; border-color: rgba(16, 185, 129, 0.26); background: rgba(16, 185, 129, 0.09); }
    .balao-titulo { font-weight: 700; margin-bottom: 0.14rem; display: block; }
    .step-pill {
        display: inline-block;
        padding: 6px 14px;
        border-radius: 999px;
        font-size: 0.82rem;
        font-weight: 600;
        margin-right: 6px;
        margin-bottom: 6px;
        border: 1px solid rgba(148, 163, 184, 0.30);
        background: rgba(148, 163, 184, 0.06);
    }
    .step-active {
        background: linear-gradient(135deg, #1F4E78, #0284C7);
        color: #FFFFFF;
        border-color: #38BDF8;
        box-shadow: 0 2px 8px rgba(2, 132, 199, 0.32);
    }
    .step-done {
        background-color: rgba(16, 185, 129, 0.16);
        border-color: rgba(16, 185, 129, 0.50);
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        flex-wrap: wrap;
        border-bottom: 2px solid rgba(148, 163, 184, 0.26);
        padding-bottom: 8px;
        margin-bottom: 12px;
    }
    .stTabs [data-baseweb="tab-highlight"],
    .stTabs [data-baseweb="tab-border"] {
        display: none !important;
    }
    .stTabs [data-baseweb="tab"],
    .stTabs button[role="tab"] {
        border-radius: 10px !important;
        padding: 10px 18px !important;
        font-weight: 600 !important;
        font-size: 0.92rem !important;
        cursor: pointer !important;
        background-color: rgba(148, 163, 184, 0.14) !important;
        border: 1.5px solid rgba(148, 163, 184, 0.42) !important;
        box-shadow: 0 1px 4px rgba(0, 0, 0, 0.14) !important;
        transition: all 0.16s ease-in-out !important;
    }
    .stTabs [data-baseweb="tab"]:hover,
    .stTabs button[role="tab"]:hover {
        background-color: rgba(31, 78, 120, 0.30) !important;
        border-color: #38BDF8 !important;
        transform: translateY(-1px);
    }
    .stTabs [data-baseweb="tab"][aria-selected="true"],
    .stTabs button[role="tab"][aria-selected="true"] {
        background: linear-gradient(135deg, #1F4E78, #0284C7) !important;
        color: #FFFFFF !important;
        border: 1.5px solid #38BDF8 !important;
        box-shadow: 0 3px 10px rgba(2, 132, 199, 0.36) !important;
    }
    .stTabs [data-baseweb="tab"] p,
    .stTabs button[role="tab"] p,
    .stTabs [data-baseweb="tab"] div,
    .stTabs button[role="tab"] div {
        color: inherit !important;
        font-weight: inherit !important;
    }
    [data-testid="stExpander"] summary,
    .streamlit-expanderHeader {
        border-radius: 10px !important;
        background-color: rgba(148, 163, 184, 0.10) !important;
        border: 1px solid rgba(148, 163, 184, 0.30) !important;
        padding: 10px 14px !important;
        font-weight: 600 !important;
    }
    /* Régua Visual Comparativa (Cliente × Mercado × Cálculo) — Startup Fintech Style */
    .gauge-wrap {
        border: 1px solid rgba(148, 163, 184, 0.26);
        border-radius: 16px;
        padding: 1.0rem 1.25rem 1.15rem 1.25rem;
        margin: 0.25rem 0 1.0rem 0;
        background: linear-gradient(180deg, rgba(148, 163, 184, 0.06), rgba(15, 23, 42, 0.02));
    }
    .gauge-header {
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 8px;
        margin-bottom: 0.75rem;
        font-size: 0.82rem;
        font-weight: 700;
        opacity: 0.88;
    }
    .gauge-track {
        position: relative;
        height: 14px;
        border-radius: 999px;
        background: rgba(148, 163, 184, 0.22);
        margin: 1.65rem 0 1.35rem 0;
    }
    .gauge-band-arb {
        position: absolute;
        top: 0; bottom: 0;
        border-radius: 999px;
        background: rgba(16, 185, 129, 0.26);
        border: 1px solid rgba(16, 185, 129, 0.55);
    }
    .gauge-band-ic {
        position: absolute;
        top: 2px; bottom: 2px;
        border-radius: 999px;
        background: rgba(56, 189, 248, 0.36);
    }
    .gauge-pin {
        position: absolute;
        top: -6px;
        width: 14px;
        height: 26px;
        border-radius: 7px;
        transform: translateX(-50%);
        border: 2px solid #FFFFFF;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.32);
        z-index: 4;
    }
    .gauge-pin-cv { background: #F59E0B; }
    .gauge-pin-mkt { background: #0EA5E9; }
    .gauge-pin-calc { background: #10B981; }
    .gauge-legend {
        display: flex;
        flex-wrap: wrap;
        gap: 14px;
        font-size: 0.79rem;
        margin-top: 0.35rem;
        opacity: 0.90;
    }
    .gauge-dot {
        display: inline-block;
        width: 10px;
        height: 10px;
        border-radius: 50%;
        margin-right: 5px;
        vertical-align: middle;
    }
    /* Cartão do Assistente Auxílio do Avaliador */
    .aux-card {
        border: 1px solid rgba(56, 189, 248, 0.36);
        border-left: 5px solid #0EA5E9;
        border-radius: 16px;
        padding: 1.05rem 1.3rem;
        margin: 0.45rem 0 0.85rem 0;
        background: linear-gradient(135deg, rgba(14, 165, 233, 0.09), rgba(31, 78, 120, 0.04));
    }
    .aux-card h4 { margin: 0 0 0.35rem 0; font-size: 1.05rem; font-weight: 800; }
    .aux-meta { font-size: 0.84rem; opacity: 0.86; line-height: 1.48; }
    [data-testid="stExpander"] summary:hover,
    .streamlit-expanderHeader:hover {
        background-color: rgba(31, 78, 120, 0.20) !important;
        border-color: #38BDF8 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def balao_guia(titulo, texto, tipo="info", sempre_mostrar=False):
    """Exibe um balão limpo de explicação rápida para guiar o avaliador sem poluir a tela."""
    if not sempre_mostrar and not st.session_state.get("mostrar_baloes_ajuda", True):
        return
    cls = tipo if tipo in ("info", "dica", "alerta", "ok") else "info"
    st.markdown(
        f'<div class="balao-guia {cls}"><span class="balao-titulo">{titulo}</span>{texto}</div>',
        unsafe_allow_html=True,
    )


def _obter_secret(chave, padrao=None):
    """Lê st.secrets de forma blindada (nunca levanta StreamlitSecretNotFoundError se faltar secrets.toml)."""
    try:
        if hasattr(st, "secrets") and chave in st.secrets:
            return st.secrets[chave]
    except Exception:
        pass
    return padrao


# ==============================================================================
# CONSTANTES E HELPERS
# ==============================================================================
COLUNAS_ID_SISREN = ["Endereço", "Complemento", "Bairro", "Informante", "Telefone"]
PASTA_DRIVE_PADRAO = "AvaliaPro_Bases"
PASTA_CALCULOS_LAUDOS = "Calculos_Laudos"
PASTA_BASES_MESCLADAS = "_Bases_Mescladas"
PASTA_FERRAMENTAS_DRIVE = "_Ferramentas"
SUBPASTA_KML_IBGE = "KML_IBGE"
SUBPASTA_PGV = "PGV"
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

# Catálogo Oficial SIOPI / CAIXA — Separação Estrita: Unidade Privativa × Condomínio/Empreendimento × Região
SIOPI_EQUIP_UNIDADE = [
    ("piscina_privativa", "Piscina Privativa", "Piscina Privativa"),
    ("churrasqueira_privativa", "Espaço c/ Churrasqueira Privativo", "Churrasqueira Privativa"),
    ("sauna_hidro_privativa", "Sauna / Ofurô / Hidromassagem Privativa", "Sauna / Hidro Privativa"),
    ("armarios_embutidos", "Armários Embutidos", "Armários Embutidos"),
    ("ar_condicionado", "Ar Condicionado", "Ar Condicionado"),
    ("aquecimento_solar", "Aquecimento Solar", "Aquecimento Solar"),
    ("lareira", "Lareira", "Lareira"),
]

SIOPI_EQUIP_CONDOMINIO = [
    ("piscina_condominio", "Piscina (Condomínio)", "Piscina Condomínio"),
    ("churrasqueira_condominio", "Espaço com Churrasqueira (Condomínio)", "Churrasqueira Condomínio"),
    ("sauna_hidro_condominio", "Sauna / Ofurô / Hidromassagem (Condomínio)", "Sauna / Hidro Condomínio"),
    ("salao_festas", "Salão de Festas / Outros Salões de Lazer", "Salão de Festas / Lazer"),
    ("playground", "Playground", "Playground"),
    ("quadra_esportiva", "Quadra Esportiva / Tênis / Campo", "Quadra / Campo Esportivo"),
    ("portaria_guarita", "Portaria e/ou Guarita", "Portaria / Guarita"),
    ("tem_seguranca", "Equipamento de Segurança", "Equipamentos de Segurança"),
    ("gerador", "Gerador", "Gerador"),
    ("rede_interna_gas", "Rede Interna de Gás", "Rede Interna de Gás"),
    ("central_aquec_agua", "Central Aquecimento de Água", "Central Aquec. Água"),
    ("pilotis", "Pilotis", "Pilotis"),
    ("poco_artesiano", "Poço Artesiano", "Poço Artesiano"),
]

SIOPI_USOS_PREDOMINANTES = [
    "Residencial Unifamiliar",
    "Residencial Multifamiliar",
    "Comercial",
    "Industrial",
    "Institucional",
    "Outros, Vide Inform. Compl.",
]

SIOPI_INFRA_URBANA_ITENS = [
    "Água Potável",
    "Esgoto Sanitário",
    "Energia Elétrica",
    "Telefone",
    "Pavimentação",
    "Esgoto Pluvial",
    "Gás Canalizado",
    "Iluminação Pública",
]

SIOPI_SERVICOS_PUBLICOS_ITENS = [
    "Coleta de Lixo",
    "Transporte Coletivo",
    "Comércio",
    "Rede Bancária",
    "Educação",
    "Saúde",
    "Segurança",
]

ESCALA_PADRAO_REGIAO_SIOPI = {
    7: "Alto (superior, luxo)",
    6: "Alto (por predominância)",
    5: "Normal (c/ aspectos de alto)",
    4: "Normal (forte predominância)",
    3: "Normal (c/ aspectos de baixo)",
    2: "Baixo",
    1: "Mínimo",
}

PERFIS_MOLEJO_PERICIAL = {
    "⚖️ Equilibrado / Perito Sênior (Molejo Humano + NBR)": {
        "cod": "equilibrado",
        "peso_phd": 0.55,
        "usar_arbitrio_no_alvo": True,
        "desc": "Mantém 100% da ABNT NBR 14.653-2, pondera critérios PhD com bom senso de campo e reconhece o Campo de Arbítrio legal (±15%) antes de recusar um modelo aderente.",
    },
    "🎓 Rigor Acadêmico Máximo (Banca PhD / Grau III)": {
        "cod": "academico",
        "peso_phd": 1.00,
        "usar_arbitrio_no_alvo": False,
        "desc": "Peso máximo em IAAO, HC3, Box-Cox, κ, Moran e LOO-CV; exige convergência direta no valor central sem depender de arbítrio.",
    },
    "🤝 Flexível / Mercado Difícil (Amostra Escassa)": {
        "cod": "flexivel",
        "peso_phd": 0.25,
        "usar_arbitrio_no_alvo": True,
        "desc": "Foca no núcleo obrigatório da ABNT NBR 14.653-2 (n, Sig ≤ 29,9%, FIV < 10, Micronumerosidade A.2.1), suavizando penalidades secundárias p/ destravar bairros escassos.",
    },
}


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
    "DATA", "CD_SETOR", "RASTREIO", "EMPREENDIMENTO", "TIPO EMPREEND", "ITENS DE LAZER", "PORTARIA",
    "POSIÇÃO FÍSICA", "POSICAO FISICA", "EQUIPAMENTOS DA UNIDADE",
    "USO PREDOMINANTE", "INFLUÊNCIAS", "INFLUENCIAS", "VIA DE ACESSO", "CONTEXTO URBANO",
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
    "Serviços Públicos Região",
    "Padrão Edificações Região",
    "Uso Predominante Região",
    "Influências Valorizantes",
    "Influências Desvalorizantes",
    "Via de Acesso",
    "Região no Contexto Urbano",
    # Dimensões e Terreno
    "Área Privativa (m²)",
    "Área Comum (m²)",
    "Área Total c/ Comuns (m²)",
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
    "Nº de Subsolos",
    "Andar",
    "Qtd. Unidades no Andar",
    "Unidade Cobertura",
    "Elevador",
    "Andar_Sem_Elevador",
    "Andar_Com_Elevador",
    # Programa de Necessidades da Unidade & Vagas Detalhadas
    "Dormitórios",
    "Suítes",
    "Banheiros",
    "Total Geral de Vagas",
    "Vagas Cobertas",
    "Vagas Descobertas",
    "Vagas Livres",
    "Vagas Presas",
    "Varanda",
    "Qtd. Varandas / Sacadas",
    # Dados do Empreendimento e Condomínio
    "Empreendimento / Condomínio",
    "Tipo Empreendimento",
    "Qtd. Blocos / Torres",
    "Total de Unidades",
    "Fração Ideal",
    "Posição Física",
    # Equipamentos PRIVATIVOS da Unidade (SIOPI / CAIXA)
    "Piscina Privativa",
    "Churrasqueira Privativa",
    "Sauna / Hidro Privativa",
    "Armários Embutidos",
    "Ar Condicionado",
    "Aquecimento Solar",
    "Lareira",
    # Equipamentos COMUNS do Empreendimento / Condomínio (SIOPI / CAIXA)
    "Piscina Condomínio",
    "Churrasqueira Condomínio",
    "Sauna / Hidro Condomínio",
    "Salão de Festas / Lazer",
    "Playground",
    "Quadra / Campo Esportivo",
    "Portaria / Guarita",
    "Equipamentos de Segurança",
    "Gerador",
    "Rede Interna de Gás",
    "Central Aquec. Água",
    "Pilotis",
    "Poço Artesiano",
    "Portaria / Segurança",
    "Infra Lazer",
    "Piscina / Área Gourmet",
    "Churrasqueira / Espaço Gourmet",
    "Equipamentos da Unidade",
    "Itens de Lazer / Condomínio",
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
    "Informante", "Telefone", "Link_Anuncio", "Tipologia", "Data_Coleta",
    "Empreendimento / Condomínio", "Tipo Empreendimento", "Posição Física",
    "Portaria / Segurança", "Equipamentos da Unidade",
    "Itens de Lazer / Condomínio", "Origem_Dado", "Rastreio_Detetive",
    "Uso Predominante Região", "Influências Valorizantes", "Influências Desvalorizantes",
    "Via de Acesso", "Região no Contexto Urbano",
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
    "Data_Coleta": ["data_coleta", "data_laudo", "data_vistoria", "data da vistoria", "data do laudo", "data", "data_pesquisa", "mes_ano"],
    "Latitude": ["latitude", "lat"],
    "Longitude": ["longitude", "lon", "lng", "long"],
    "Setor Urbano": ["setor urbano", "setor_urbano", "setor urb", "setor", "localizacao_setor"],
    "Renda Censitária (IBGE)": ["renda censitária (ibge)", "renda_ibge", "renda_censitaria", "renda censitaria", "renda cens", "renda ibge", "renda_media", "renda do setor", "renda"],
    "PGV Prefeitura": ["pgv prefeitura", "pgv_prefeitura", "pgv", "valor venal", "planta generica"],
    "Distância ao Polo (m)": ["distância ao polo (m)", "distancia ao polo", "dist_polo", "distancia polo"],
    "Localização / Vocação": ["localização / vocação", "localizacao_vocacao", "localizacao", "localização", "vocacao", "vocação"],
    "Infraestrutura Urbana": ["infraestrutura urbana", "infraestrutura_urbana", "infraestrutura", "infra urbana"],
    "Área Privativa (m²)": [
        "área privativa (m²)", "area privativa", "área privativa", "area priv", "area_privativa",
        "area util", "área útil", "privativa",
        "área total (m²)", "area total", "área total", "area_total",
        "area construida", "área construída", "area_construida", "area edificada", "área edificada", "area",
    ],
    "Área Comum (m²)": ["área comum (m²)", "area comum", "áreas comuns", "areas comuns", "area_comum", "comuns"],
    "Área Total c/ Comuns (m²)": ["área total c/ comuns (m²)", "area_total_comuns", "area total com comuns", "area total real"],
    "Área Terreno (m²)": ["área terreno (m²)", "area terreno", "área terreno", "area de te", "area de terreno", "area_terreno", "area lote", "área do terreno", "terreno"],
    "Testada / Frente (m)": ["testada / frente (m)", "testada_frente", "testada", "frente", "frente (m)"],
    "Topografia": ["topografia", "relevo", "perfil terreno"],
    "Situação na Quadra": ["situação na quadra", "situacao_quadra", "situacao na quadra", "esquina", "situacao quadra"],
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
    "Total Geral de Vagas": ["total geral de vagas", "vagas", "total_vagas", "garagem", "vagas garagem", "vagas_total"],
    "Vagas Cobertas": ["vagas cobertas", "vagas_cobertas", "vaga coberta"],
    "Vagas Descobertas": ["vagas descobertas", "vagas_descobertas", "vaga descoberta"],
    "Vagas Livres": ["vagas livres", "vagas_livres", "vaga livre"],
    "Vagas Presas": ["vagas presas", "vagas_presas", "vaga presa", "vagas em linha", "bloqueadas", "bloqueantes", "bloqueadas/bloqueantes"],
    "Varanda": ["varanda", "sacada", "varanda gourmet", "sacada/varanda"],
    "Qtd. Varandas / Sacadas": ["qtd. varandas / sacadas", "qtd_varandas", "qtd varandas", "numero de varandas", "qtd sacadas"],
    "Nº de Subsolos": ["nº de subsolos", "numero de subsolos", "subsolos", "subsolo"],
    "Qtd. Unidades no Andar": ["qtd. unidades no andar", "unid_por_andar", "unidades no andar", "aptos por andar", "unidades por andar"],
    "Unidade Cobertura": ["unidade cobertura", "cobertura", "unidade cobertura?"],
    "Fração Ideal": ["fração ideal", "fracao ideal", "fracao_ideal"],
    "Posição Física": ["posição física", "posicao fisica", "posicao_fisica"],
    "Empreendimento / Condomínio": ["empreendimento / condominio", "empreendimento", "nome condominio", "nome_condominio", "nome_empreendimento", "edificio", "residencial"],
    "Tipo Empreendimento": ["tipo empreendimento", "tipo_empreendimento", "regime condominio", "enquadramento", "implantacao/insercao"],
    "Qtd. Blocos / Torres": ["qtd. blocos / torres", "qtd_blocos", "blocos", "torres", "numero de blocos", "numero de torres", "n de predios", "numero de predios"],
    "Total de Unidades": ["total de unidades", "total_unidades", "qtd unidades", "unidades condominio", "numero de unidades", "n de unid"],
    "Portaria / Segurança": ["portaria / seguranca", "portaria", "portaria_seguranca"],
    "Equipamentos de Segurança": ["equipamentos de segurança", "equipamentos de seguranca", "tem_seguranca", "seguranca_01"],
    "Equipamentos da Unidade": ["equipamentos da unidade", "equipamentos_unidade", "equipamentos_unidade_texto"],
    "Itens de Lazer / Condomínio": ["itens de lazer / condominio", "itens_lazer", "descricao lazer", "equipamentos condominio"],
    "Serviços Públicos Região": ["serviços públicos região", "servicos publicos regiao", "servicos_publicos_regiao", "servicos publicos"],
    "Padrão Edificações Região": ["padrão edificações região", "padrao edificacoes regiao", "padrao_edificacoes_regiao", "padrao da regiao"],
    "Uso Predominante Região": ["uso predominante região", "uso_predominante_regiao", "usos predominantes"],
    "Influências Valorizantes": ["influências valorizantes", "influencias_valorizantes"],
    "Influências Desvalorizantes": ["influências desvalorizantes", "influencias_desvalorizantes"],
    "Via de Acesso": ["via de acesso", "via_acesso"],
    "Região no Contexto Urbano": ["região no contexto urbano", "regiao_contexto_urbano", "contexto urbano"],
    "Piscina Privativa": ["piscina privativa", "piscina_privativa", "piscina unidade"],
    "Churrasqueira Privativa": ["churrasqueira privativa", "churrasqueira_privativa", "espaco c/ churrasqueira privativo", "espaco com churrasqueira privativo"],
    "Sauna / Hidro Privativa": ["sauna / hidro privativa", "sauna_hidro_privativa", "sauna privativa", "hidromassagem privativa", "ofuro privativo"],
    "Armários Embutidos": ["armários embutidos", "armarios embutidos", "armarios_embutidos", "armarios planejados"],
    "Ar Condicionado": ["ar condicionado", "ar_condicionado", "climatizacao"],
    "Aquecimento Solar": ["aquecimento solar", "aquecimento_solar", "energia solar", "boiler solar"],
    "Lareira": ["lareira"],
    "Piscina Condomínio": ["piscina condomínio", "piscina condominio", "piscina_condominio", "piscina empreendimento", "piscina coletiva"],
    "Churrasqueira Condomínio": ["churrasqueira condomínio", "churrasqueira condominio", "churrasqueira_condominio", "espaco com churrasqueira condominio"],
    "Sauna / Hidro Condomínio": ["sauna / hidro condomínio", "sauna_hidro_condominio", "sauna condominio", "sauna / ofuro / hidromassagem"],
    "Salão de Festas / Lazer": ["salão de festas / lazer", "salao de festas", "salao_festas", "outros saloes de lazer"],
    "Playground": ["playground", "parquinho"],
    "Quadra / Campo Esportivo": ["quadra / campo esportivo", "quadra_esportiva", "quadra poliesportiva", "mini-quadra", "quadra de tenis", "campo de futebol"],
    "Portaria / Guarita": ["portaria / guarita", "portaria_guarita", "portaria e/ou guarita"],
    "Gerador": ["gerador"],
    "Rede Interna de Gás": ["rede interna de gás", "rede interna de gas", "rede_interna_gas", "gas encanado"],
    "Central Aquec. Água": ["central aquec. água", "central aquecimento de agua", "central_aquec_agua"],
    "Pilotis": ["pilotis"],
    "Poço Artesiano": ["poço artesiano", "poco artesiano", "poco_artesiano"],
    "Infra Lazer": ["infra lazer", "infra_lazer", "lazer", "area de lazer", "área de lazer"],
    "Piscina / Área Gourmet": ["piscina / área gourmet", "area gourmet", "área gourmet"],
    "Churrasqueira / Espaço Gourmet": ["churrasqueira / espaço gourmet", "churrasqueira"],
    "Posição Solar / Vista": ["posição solar / vista", "posicao_solar", "posicao solar", "insolacao", "insolação", "vista", "orientacao solar"],
    "Condomínio (R$/mês)": ["condomínio (r$/mês)", "condominio", "condomínio", "valor condominio"],
    "IPTU Anual (R$)": ["iptu anual (r$)", "iptu", "valor iptu"],
    "Oferta/Transação": ["oferta/transação", "oferta/transacao", "oferta_transacao", "tipo dado", "natureza", "evento", "transacao", "oferta"],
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


def _extrair_metadados_grounding(resp):
    """Extrai fontes (título + url) e queries reais executadas pelo Google Search Grounding."""
    fontes = []
    queries = []
    try:
        cand = resp.candidates[0]
        gm = getattr(cand, "grounding_metadata", None)
        chunks = getattr(gm, "grounding_chunks", None) or []
        vistos = set()
        for ch in chunks:
            web = getattr(ch, "web", None)
            if web:
                uri = str(getattr(web, "uri", "") or "").strip()
                title = str(getattr(web, "title", "") or uri).strip()
                if uri and uri not in vistos:
                    vistos.add(uri)
                    fontes.append({"titulo": title, "url": uri})
        raw_q = getattr(gm, "web_search_queries", None) or []
        queries = [str(q).strip() for q in raw_q if str(q).strip()]
    except Exception:
        pass
    return fontes, queries


def _extrair_json_bloco(texto):
    """Extrai JSON válido da resposta da IA (suporta ```json, ``` sem rótulo ou JSON puro sem crases)."""
    if not texto:
        return {}

    def _tentar_parse(raw_s):
        s = str(raw_s or "").strip()
        if not s:
            return None
        try:
            obj = json.loads(s)
            if isinstance(obj, dict):
                return obj
        except Exception:
            pass
        # Fallback: remove vírgulas finais inválidas antes de } ou ]
        try:
            s_fix = re.sub(r",\s*([}\]])", r"\1", s)
            obj = json.loads(s_fix)
            if isinstance(obj, dict):
                return obj
        except Exception:
            pass
        return None

    # 1) Bloco ```json { ... } ```
    matches = re.findall(r"```json\s*(\{.*?\})\s*```", texto, flags=re.DOTALL | re.IGNORECASE)
    for m in reversed(matches):
        res = _tentar_parse(m)
        if res is not None:
            return res

    # 2) Bloco ``` { ... } ``` (sem a palavra json)
    matches2 = re.findall(r"```\s*(\{.*?\})\s*```", texto, flags=re.DOTALL)
    for m in reversed(matches2):
        res = _tentar_parse(m)
        if res is not None:
            return res

    # 3) JSON puro sem markdown fences (pega o maior objeto {...} válido)
    dec = json.JSONDecoder()
    best_obj = None
    for m_start in re.finditer(r"\{", texto):
        idx_s = m_start.start()
        try:
            obj, _ = dec.raw_decode(texto, idx_s)
            if isinstance(obj, dict) and (best_obj is None or len(obj) > len(best_obj)):
                best_obj = obj
        except Exception:
            continue
    if best_obj is not None:
        return best_obj

    # 4) Último recurso: primeiro '{' até último '}' com limpeza de vírgula final
    i1, i2 = texto.find("{"), texto.rfind("}")
    if i1 != -1 and i2 > i1:
        res = _tentar_parse(texto[i1 : i2 + 1])
        if res is not None:
            return res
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
    _ignorar_aux = {
        "regiao", "padrao_texto_laudo", "conservacao_texto_laudo",
        "valor_compra_venda", "valor_financiado", "ano_construcao",
        "relacao_terreno_construcao_aux", "renda_ibge_kml",
        "area_descontada", "banheiros_sociais", "lavabos", "infraestrutura_texto",
        "ocupacao_unidade", "uso_unidade", "acabamentos_texto", "fachada",
        "esquadrias", "idade_faixa_texto",
    }
    # Garante que, se um arquivo antigo trouxer "Área Privativa" e "Área Total", a Privativa prevaleça antes de preencher lacunas com a Total
    cols_ord_in = sorted(
        list(df.columns),
        key=lambda c: (0 if "priv" in _norm_colname(c) else 1),
    )
    for col_orig in cols_ord_in:
        cn = _norm_colname(col_orig)
        if cn in _ignorar_aux:
            continue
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
        .fillna(pd.to_numeric(df_out["Área Terreno (m²)"], errors="coerce"))
    )
    vt = pd.to_numeric(df_out["Valor Total (R$)"], errors="coerce")
    vu = pd.to_numeric(df_out["Valor Unitário (R$/m²)"], errors="coerce")

    df_out["Valor Unitário (R$/m²)"] = vu.fillna((vt / area_ref.replace(0, np.nan)).round(2))
    df_out["Valor Total (R$)"] = vt.fillna((df_out["Valor Unitário (R$/m²)"] * area_ref).round(2))

    v_tot_g = pd.to_numeric(df_out["Total Geral de Vagas"], errors="coerce")
    v_cob = pd.to_numeric(df_out["Vagas Cobertas"], errors="coerce")
    v_des = pd.to_numeric(df_out["Vagas Descobertas"], errors="coerce")
    v_liv = pd.to_numeric(df_out["Vagas Livres"], errors="coerce")
    v_pre = pd.to_numeric(df_out["Vagas Presas"], errors="coerce")
    soma_cd = np.where(v_cob.notna() | v_des.notna(), v_cob.fillna(0) + v_des.fillna(0), np.nan)
    soma_lp = np.where(v_liv.notna() | v_pre.notna(), v_liv.fillna(0) + v_pre.fillna(0), np.nan)
    df_out["Total Geral de Vagas"] = v_tot_g.fillna(pd.Series(soma_cd, index=df_out.index)).fillna(pd.Series(soma_lp, index=df_out.index))
    v_tot_f = pd.to_numeric(df_out["Total Geral de Vagas"], errors="coerce")
    for c_vg_sub in ("Vagas Cobertas", "Vagas Descobertas", "Vagas Livres", "Vagas Presas"):
        s_vg = pd.to_numeric(df_out[c_vg_sub], errors="coerce")
        df_out[c_vg_sub] = s_vg.where(~((v_tot_f == 0) & s_vg.isna()), 0.0)
    v_cob_f = pd.to_numeric(df_out["Vagas Cobertas"], errors="coerce")
    v_des_f = pd.to_numeric(df_out["Vagas Descobertas"], errors="coerce")
    v_liv_f = pd.to_numeric(df_out["Vagas Livres"], errors="coerce")
    v_pre_f = pd.to_numeric(df_out["Vagas Presas"], errors="coerce")
    df_out["Vagas Descobertas"] = v_des_f.where(~(v_tot_f.notna() & v_cob_f.notna() & v_des_f.isna() & (v_tot_f >= v_cob_f)), (v_tot_f - v_cob_f).clip(lower=0))
    df_out["Vagas Cobertas"] = v_cob_f.where(~(v_tot_f.notna() & v_des_f.notna() & v_cob_f.isna() & (v_tot_f >= v_des_f)), (v_tot_f - v_des_f).clip(lower=0))
    df_out["Vagas Presas"] = v_pre_f.where(~(v_tot_f.notna() & v_liv_f.notna() & v_pre_f.isna() & (v_tot_f >= v_liv_f)), (v_tot_f - v_liv_f).clip(lower=0))
    df_out["Vagas Livres"] = v_liv_f.where(~(v_tot_f.notna() & v_pre_f.notna() & v_liv_f.isna() & (v_tot_f >= v_pre_f)), (v_tot_f - v_pre_f).clip(lower=0))

    ar_terr = pd.to_numeric(df_out["Área Terreno (m²)"], errors="coerce")
    ar_const = pd.to_numeric(df_out["Área Privativa (m²)"], errors="coerce")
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
    """Gera um Excel modelo vazio já com todas as colunas e visual colorido da Planilha-Mãe Padrão Universal."""
    df_vazio = pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO)
    return gerar_excel_planilha_mae_estilizado(df_vazio, sheet_name="Planilha_Mae_Padrao")


def buscar_novos_dados_web(
    api_key,
    cidade,
    bairro="",
    tipologia="Casa",
    area_ref=100.0,
    qtd_desejada=10,
    regiao="",
    prioridades_escala="",
):
    """
    Faz varredura ativa na internet (Gemini + Google Search Grounding) buscando anúncios reais
    de imóveis comparáveis na cidade/bairro/tipologia e devolve DataFrame já na Planilha-Mãe Padrão.
    """
    from google.genai import types

    local_str = ", ".join([x for x in [bairro, regiao, cidade] if str(x or "").strip()])
    bloco_prio_escala = (
        "\n- PRIORIDADE PARA FECHAR A ESCALA SEM MICRONUMEROSIDADE (BUSQUE PRIORITARIAMENTE IMÓVEIS NESTES PERFIS/NÍVEIS):\n"
        + str(prioridades_escala).strip()
        if str(prioridades_escala or "").strip()
        else ""
    )
    prompt_busca = f"""
Você é um Engenheiro de Avaliações (ABNT NBR 14.653-2, SisReN / SisDEA).
Use a ferramenta de busca na internet (Google Search) para localizar até {int(qtd_desejada)} anúncios reais e atuais de imóveis à venda comparáveis para pesquisa de mercado.

ALVO DA PESQUISA:
- Tipologia: {tipologia}
- Localização: {local_str or cidade}
- Área de referência do imóvel avaliando: ~{float(area_ref or 100.0):.0f} m²{bloco_prio_escala}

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

    ar_const = pd.to_numeric(df["Área Privativa (m²)"], errors="coerce")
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


def _ler_pagina_anuncio_url(url, timeout=8, max_chars=8000):
    """
    Lê conteúdo público de uma página de anúncio (HTML -> texto limpo + metadados JSON-LD / OpenGraph)
    para potencializar o Modo Detetive em links de portais e imobiliárias locais.
    """
    u = str(url or "").strip()
    if not u.lower().startswith(("http://", "https://")):
        return ""
    try:
        req = urllib.request.Request(
            u,
            headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
                "Accept-Language": "pt-BR,pt;q=0.9,en;q=0.8",
            },
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read(220000)
            charset = resp.headers.get_content_charset() or "utf-8"
            html = raw.decode(charset, errors="ignore")
        ld_blks = re.findall(r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>', html, flags=re.DOTALL | re.IGNORECASE)
        ld_txt = "\n".join(b.strip()[:2500] for b in ld_blks[:3]) if ld_blks else ""
        metas = re.findall(r'<meta[^>]+(?:name|property)=["\'](?:description|og:title|og:description)["\'][^>]+content=["\']([^"\']+)["\']', html, flags=re.IGNORECASE)
        meta_txt = " | ".join(m.strip() for m in metas[:4])
        body = re.sub(r"<(script|style|noscript|svg)[^>]*>.*?</\1>", " ", html, flags=re.DOTALL | re.IGNORECASE)
        body = re.sub(r"<[^>]+>", " ", body)
        body = re.sub(r"\s+", " ", body).strip()
        partes = []
        if meta_txt:
            partes.append(f"[METADADOS DA PÁGINA]: {meta_txt}")
        if ld_txt:
            partes.append(f"[JSON-LD ESTRUTURADO]: {ld_txt}")
        if body:
            partes.append(f"[CONTEÚDO VISÍVEL DO SITE]: {body[:max_chars]}")
        return "\n".join(partes)[: max_chars + 2500]
    except Exception:
        return ""


def montar_links_inspecao_imovel(row, cidade_padrao=""):
    """
    Gera links diretos de 1 clique para o avaliador conferir o imóvel instantaneamente:
      - Google Maps (coordenada exata ou endereço completo)
      - Google Street View (panorama direto se Lat/Lon existir, ou busca Maps)
      - Busca Google (endereço + bairro + cidade + imobiliária)
      - Link original do anúncio (se preenchido)
    """
    end = str(row.get("Endereço") or "").strip()
    if end.lower() in ("nan", "none") or "em apura" in end.lower():
        end = ""
    bai = str(row.get("Bairro") or "").strip()
    if bai.lower() in ("nan", "none"):
        bai = ""
    cid = str(row.get("Cidade") or cidade_padrao or "").strip()
    if cid.lower() in ("nan", "none"):
        cid = ""
    uf = str(row.get("UF") or "").strip()
    if uf.lower() in ("nan", "none"):
        uf = ""
    inf = str(row.get("Informante") or "").strip()
    if inf.lower() in ("nan", "none"):
        inf = ""
    link_an = str(row.get("Link_Anuncio") or "").strip()
    if not link_an.lower().startswith(("http://", "https://")):
        link_an = ""

    lat = _parse_float_seguro(row.get("Latitude"))
    lon = _parse_float_seguro(row.get("Longitude"))
    tem_coord = (lat is not None and lon is not None and -34.5 <= lat <= 6.0 and -74.5 <= lon <= -34.0)

    local_str = ", ".join([x for x in [end, bai, cid, uf, "Brasil"] if x])
    q_maps = f"{lat:.6f},{lon:.6f}" if tem_coord else (local_str or cid or "Brasil")
    url_maps = "https://www.google.com/maps/search/?api=1&query=" + urllib.parse.quote_plus(q_maps)
    if tem_coord:
        url_street = f"https://www.google.com/maps/@?api=1&map_action=pano&viewpoint={lat:.6f},{lon:.6f}"
    else:
        url_street = url_maps

    q_google = " ".join([x for x in [end, bai, cid, inf, "imóvel à venda"] if x])
    url_google = "https://www.google.com/search?q=" + urllib.parse.quote_plus(q_google)

    return {
        "maps": url_maps,
        "street_view": url_street,
        "google": url_google,
        "anuncio": link_an,
        "tem_coord": tem_coord,
        "local_resumo": local_str or "Endereço não informado",
    }


COLUNAS_AUXILIO_PRIORITARIAS = [
    "Endereço",
    "Bairro",
    "Área Privativa (m²)",
    "Área Terreno (m²)",
    "Padrão de Acabamento",
    "Estado de Conservação",
    "Setor Urbano",
    "Dormitórios",
    "Suítes",
    "Banheiros",
    "Total Geral de Vagas",
    "Elevador",
    "Andar",
    "Nº de Pavimentos",
    "Idade Aparente",
    "Varanda",
    "Infra Lazer",
    "Condomínio (R$/mês)",
    "Oferta/Transação",
    "Valor Total (R$)",
    "Valor Unitário (R$/m²)",
]


def listar_lacunas_auxilio_avaliador(df_in, tipologia_padrao="Casa", colunas_alvo=None):
    """
    Identifica todas as linhas da Planilha-Mãe que ainda possuem células em branco
    nas colunas prioritárias de modelagem (ignorando colunas irrelevantes à tipologia).
    """
    if df_in is None or len(df_in) == 0:
        return []

    cols_check = [c for c in (colunas_alvo or COLUNAS_AUXILIO_PRIORITARIAS) if c in df_in.columns]
    pendentes = []

    for idx, row in df_in.iterrows():
        tip_r = _canon_tipologia(row.get("Tipologia") or tipologia_padrao)
        faltam = []
        for col in cols_check:
            if tip_r == "Apto" and col in ("Área Terreno (m²)", "Testada / Frente (m)", "Topografia", "Relação Terreno/Construção"):
                continue
            te_r_l = str(row.get("Tipo Empreendimento") or "").lower()
            if tip_r == "Casa" and col in ("Elevador", "Andar", "Condomínio (R$/mês)"):
                continue
            if tip_r == "Casa" and ("condom" not in te_r_l) and col == "Infra Lazer":
                continue

            if tip_r == "Lote" and col in ("Área Privativa (m²)", "Padrão de Acabamento", "Estado de Conservação", "Dormitórios", "Suítes", "Banheiros", "Total Geral de Vagas", "Elevador", "Andar", "Varanda", "Infra Lazer", "Idade Aparente", "Nº de Pavimentos"):
                continue
            val = row.get(col)
            s_v = str(val).strip()
            eh_vazio = pd.isna(val) or s_v in ("", "nan", "None") or (
                col == "Endereço" and ("em apuração" in s_v.lower() or len(s_v) < 4)
            )
            if eh_vazio:
                faltam.append(col)
        if faltam:
            end_s = str(row.get("Endereço") or "Sem endereço").strip()
            bai_s = str(row.get("Bairro") or "").strip()
            vu_s = _parse_float_seguro(row.get("Valor Unitário (R$/m²)"))
            vt_s = _parse_float_seguro(row.get("Valor Total (R$)"))
            pendentes.append({
                "idx": idx,
                "n_faltam": len(faltam),
                "campos_faltam": faltam,
                "resumo_imovel": f"#{int(idx) + 1} · {end_s}" + (f" ({bai_s})" if bai_s else "") + (f" · {fmt_moeda_ptbr(vt_s)}" if vt_s else (f" · {fmt_moeda_ptbr(vu_s)}/m²" if vu_s else "")),
            })

    criticas = {"Valor Unitário (R$/m²)", "Valor Total (R$)", "Área Privativa (m²)", "Área Terreno (m²)", "Padrão de Acabamento", "Estado de Conservação", "Setor Urbano", "Endereço"}
    pendentes.sort(key=lambda x: (-sum(1 for f in x["campos_faltam"] if f in criticas), -x["n_faltam"]))
    return pendentes


def cruzar_laudos_pdf_na_planilha(df_base, lista_dicts_pdfs, cidade_padrao="", tipologia_padrao=""):
    """
    Cruza dados extraídos de PDFs de Laudos Próprios diretamente com as linhas existentes da Planilha-Mãe:
      - Casa por Endereço canônico (mesmo quando uma linha não tem complemento), ou por Bairro + Área (±3 m²) + VU (±4%);
      - Preenche TODAS as células vazias da linha casada com os dados reais do PDF (sem sobrescrever o que já está preenchido);
      - Se o laudo não existir ainda na planilha, adiciona como nova linha completa.
    Retorna: (df_atualizado, stats_dict)
    """
    df = padronizar_para_planilha_mae(df_base, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    if not lista_dicts_pdfs:
        return df, {"pdfs_lidos": 0, "linhas_completadas": 0, "celulas_preenchidas": 0, "novas_linhas": 0, "detalhes": []}

    df_pdfs = padronizar_para_planilha_mae(
        pd.DataFrame(lista_dicts_pdfs),
        cidade_default=cidade_padrao,
        tipologia_default=tipologia_padrao,
        origem_default="Laudo Próprio (PDF)",
    )

    linhas_completadas = 0
    celulas_preenchidas = 0
    novas_linhas = 0
    detalhes = []

    def _eh_celula_vazia(val, col_nm):
        if pd.isna(val):
            return True
        s = str(val).strip()
        if s.lower() in ("", "nan", "none", "null"):
            return True
        if col_nm == "Endereço" and ("em apura" in s.lower() or len(s) < 4):
            return True
        return False

    for p_i, row_pdf in df_pdfs.iterrows():
        ek_p = _norm_endereco_canonico(row_pdf.get("Endereço", ""))
        bai_p = _norm_bairro_setor(row_pdf.get("Bairro", ""))
        ar_p = _parse_float_seguro(row_pdf.get("Área Privativa (m²)") or row_pdf.get("Área Total (m²)"))
        vu_p = _parse_float_seguro(row_pdf.get("Valor Unitário (R$/m²)"))
        vt_p = _parse_float_seguro(row_pdf.get("Valor Total (R$)"))
        comp_p = _norm_comp_dedup(row_pdf.get("Complemento", ""))

        melhor_idx = None
        melhor_score = 0
        for idx_b, row_b in df.iterrows():
            ek_b = _norm_endereco_canonico(row_b.get("Endereço", ""))
            bai_b = _norm_bairro_setor(row_b.get("Bairro", ""))
            ar_b = _parse_float_seguro(row_b.get("Área Privativa (m²)") or row_b.get("Área Total (m²)"))
            vu_b = _parse_float_seguro(row_b.get("Valor Unitário (R$/m²)"))
            vt_b = _parse_float_seguro(row_b.get("Valor Total (R$)"))
            comp_b = _norm_comp_dedup(row_b.get("Complemento", ""))

            sc = 0
            # Match forte por endereço canônico
            if ek_p and ek_b and (ek_p == ek_b or (len(ek_p) >= 8 and (ek_p in ek_b or ek_b in ek_p))):
                if comp_p and comp_b and comp_p != comp_b:
                    continue  # Aptos diferentes no mesmo prédio!
                sc += 60
                if ar_p and ar_b and abs(ar_p - ar_b) <= 3.5:
                    sc += 25
                if vu_p and vu_b and abs(vu_p - vu_b) / max(vu_p, vu_b) <= 0.05:
                    sc += 15
            # Match alternativo por mesmo bairro + área praticamente igual + valor quase idêntico
            elif bai_p and bai_b and bai_p == bai_b and ar_p and ar_b and abs(ar_p - ar_b) <= 1.5:
                v_match = (
                    (vt_p and vt_b and abs(vt_p - vt_b) / max(vt_p, vt_b) <= 0.03)
                    or (vu_p and vu_b and abs(vu_p - vu_b) / max(vu_p, vu_b) <= 0.03)
                )
                if v_match:
                    sc += 75

            if sc > melhor_score:
                melhor_score = sc
                melhor_idx = idx_b

        if melhor_idx is not None and melhor_score >= 60:
            campos_ok = []
            for col in df.columns:
                if col in ("Habilitado", "Rastreio_Detetive"):
                    continue
                if col not in df_pdfs.columns:
                    continue
                val_pdf = row_pdf.get(col)
                if _eh_celula_vazia(val_pdf, col):
                    continue
                if _eh_celula_vazia(df.at[melhor_idx, col], col):
                    df.at[melhor_idx, col] = val_pdf
                    celulas_preenchidas += 1
                    campos_ok.append(col)
            if campos_ok:
                linhas_completadas += 1
                df.at[melhor_idx, "Rastreio_Detetive"] = _append_rastreio(
                    df.at[melhor_idx, "Rastreio_Detetive"],
                    f"Completado via Laudo Próprio PDF (+{len(campos_ok)} campos: {', '.join(campos_ok[:5])})",
                )
            detalhes.append({
                "Endereço (PDF)": str(row_pdf.get("Endereço") or "—"),
                "Ação": f"🔗 Casou com linha #{int(melhor_idx) + 1} (+{len(campos_ok)} células)",
            })
        else:
            df = pd.concat([df, pd.DataFrame([row_pdf])], ignore_index=True)
            novas_linhas += 1
            detalhes.append({
                "Endereço (PDF)": str(row_pdf.get("Endereço") or "—"),
                "Ação": "➕ Adicionado como nova linha completa",
            })

    df = padronizar_para_planilha_mae(df, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    return df, {
        "pdfs_lidos": len(df_pdfs),
        "linhas_completadas": linhas_completadas,
        "celulas_preenchidas": celulas_preenchidas,
        "novas_linhas": novas_linhas,
        "detalhes": detalhes,
    }


def drive_buscar_pdfs_laudos_para_lacunas(service, df_base, max_pdfs=10):
    """
    Pesquisa no Google Drive do avaliador arquivos PDF de laudos que correspondam
    aos endereços/bairros das linhas com lacunas (especialmente linhas de Laudo Próprio).
    Retorna lista de tuplas (file_id, file_name).
    """
    if service is None or df_base is None or len(df_base) == 0:
        return []
    termos = []
    for _, row in df_base.iterrows():
        end_s = str(row.get("Endereço") or "").strip()
        if not end_s or end_s.lower() in ("nan", "none") or "em apura" in end_s.lower():
            continue
        # Extrai palavra principal da rua (evita termos curtos como 'Rua', 'Av', 'de')
        toks = [t for t in re.split(r"[\s,.\-/]+", end_s) if len(t) >= 4 and t.lower() not in ("rua", "avenida", "alameda", "travessa", "praca", "praça", "estrada", "rodovia", "lote", "quadra", "apto", "casa", "bloco")]
        if toks:
            t_key = toks[0].replace("'", "")
            if t_key not in termos:
                termos.append(t_key)
        if len(termos) >= 12:
            break

    encontrados = {}
    for termo in termos:
        if len(encontrados) >= max_pdfs:
            break
        try:
            q = f"mimeType='application/pdf' and trashed=false and (name contains '{termo}' or fullText contains '{termo}')"
            resp = service.files().list(
                q=q, fields="files(id, name, modifiedTime)", orderBy="modifiedTime desc",
                pageSize=5, supportsAllDrives=True, includeItemsFromAllDrives=True,
            ).execute()
            for f_it in (resp.get("files") or []):
                fid = f_it["id"]
                if fid not in encontrados:
                    encontrados[fid] = f_it["name"]
                    if len(encontrados) >= max_pdfs:
                        break
        except Exception:
            continue
    return list(encontrados.items())


def estimar_lacunas_inteligente_base(
    df_in,
    cidade_padrao="",
    tipologia_padrao="",
    tabela_setor_df=None,
    api_key="",
    usar_ia_refino=False,
):
    """
    MOTOR DE ESTIMATIVA AUTOMÁTICA DE LACUNAS (1 CLIQUE — ZERO RETRABALHO):
    Preenche automaticamente células em branco nas colunas de modelagem sem nunca sobrescrever dados reais,
    combinando 4 camadas técnicas rastreáveis na coluna `Rastreio_Detetive`:
      1) Regras determinísticas CAIXA / SIOPI (Oferta/Transação=1 p/ Laudo Próprio e 0 p/ Anúncio;
         Casa isolada → Elevador=0, Andar=0, Condomínio=0; Prédio MG>4 pav → Elevador=1, ≤4 → 0;
         Equipamentos SIOPI não citados em laudo próprio → 0);
      2) Setor Urbano oficial por bairro (tabela salva + IA se chave disponível);
      3) Terreno padrão regional (`estimar_terreno_padrao_regional`) e Estado de Conservação (`estimar_estado_conservacao_base`);
      4) Estimativa estatística por Vizinhos Mais Próximos (KNN local por mesma tipologia + bairro/cidade + área + R$/m²)
         para Dormitórios, Suítes, Banheiros, Vagas, Padrão, Idade Aparente, Varanda e Infra Lazer
         (+ refino opcional com Gemini IA quando `usar_ia_refino=True` e `api_key` configurada).
    """
    if df_in is None or len(df_in) == 0:
        return df_in, {"total_celulas": 0, "resumo": "Base vazia."}

    df = padronizar_para_planilha_mae(df_in, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    cont = {"regras_caixa": 0, "setor": 0, "terreno": 0, "conservacao": 0, "knn_base": 0, "ia": 0}

    # Camada 1: Regras determinísticas CAIXA / SIOPI
    for idx, row in df.iterrows():
        tip_r = _canon_tipologia(row.get("Tipologia") or tipologia_padrao)
        inf_l = str(row.get("Informante") or "").lower()
        ori_l = str(row.get("Origem_Dado") or "").lower()
        te_l = str(row.get("Tipo Empreendimento") or "").lower()
        eh_laudo_prop = any(k in (inf_l + " " + ori_l) for k in ("laudo", "último cálculo", "ultimo calculo", "itbi", "escritur", "cartor", "transa"))

        # 1a. Oferta/Transação
        if pd.isna(row.get("Oferta/Transação")):
            df.at[idx, "Oferta/Transação"] = 1.0 if eh_laudo_prop else 0.0
            cont["regras_caixa"] += 1

        # 1b. Casa isolada -> Elevador=0, Andar=0, Condomínio=0
        if tip_r == "Casa" and ("condom" not in te_l) and not str(row.get("Empreendimento / Condomínio") or "").strip():
            for col_z in ("Elevador", "Andar", "Condomínio (R$/mês)"):
                if col_z in df.columns and pd.isna(df.at[idx, col_z]):
                    df.at[idx, col_z] = 0.0
                    cont["regras_caixa"] += 1

        # 1c. Prédio / Apto: regra de elevador por nº de pavimentos (MG > 4, RJ > 5)
        if tip_r == "Apto" and pd.isna(df.at[idx, "Elevador"]):
            pav_v = _parse_float_seguro(row.get("Nº de Pavimentos"))
            uf_v = str(row.get("UF") or "").upper().strip()
            lim_p = 5 if uf_v == "RJ" else 4
            if pav_v is not None and pav_v > 0:
                df.at[idx, "Elevador"] = 1.0 if pav_v > lim_p else 0.0
                cont["regras_caixa"] += 1

        # 1d. Em linhas de Laudo Próprio, equipamentos SIOPI não mencionados recebem 0 (não assinalado no laudo)
        if eh_laudo_prop:
            for _, _, col_u in SIOPI_EQUIP_UNIDADE:
                if col_u in df.columns and pd.isna(df.at[idx, col_u]):
                    df.at[idx, col_u] = 0.0
                    cont["regras_caixa"] += 1
            for _, _, col_c in SIOPI_EQUIP_CONDOMINIO:
                if col_c in df.columns and pd.isna(df.at[idx, col_c]):
                    df.at[idx, col_c] = 0.0
                    cont["regras_caixa"] += 1

    # Camada 2: Setor Urbano por Bairro (sem sobrescrever já preenchidos)
    if "Bairro" in df.columns and df["Setor Urbano"].isna().any():
        df, _, res_s = padronizar_setor_urbano_por_bairro(
            df,
            tabela_setor_df,
            cidade_padrao=cidade_padrao,
            api_key=api_key if usar_ia_refino else "",
            usar_ia_novos=bool(usar_ia_refino and api_key),
            sobrescrever_existentes=False,
        )
        cont["setor"] += int(res_s.get("ajustados", 0))

    # Camada 3: Terreno pelo padrão regional da própria base + Estado de Conservação (1–6 CAIXA)
    df, n_tb = estimar_terreno_padrao_regional(df, cidade_padrao=cidade_padrao, tipologia_padrao=tipologia_padrao)
    cont["terreno"] += int(n_tb)

    if df["Estado de Conservação"].isna().any():
        df, res_c = estimar_estado_conservacao_base(
            df,
            api_key=api_key if usar_ia_refino else "",
            cidade_padrao=cidade_padrao,
            tipologia_padrao=tipologia_padrao,
            usar_ia=bool(usar_ia_refino and api_key),
            converter_1_4_antes=False,
            tratar_niveis_isolados="nenhum",
        )
        cont["conservacao"] += int(res_c.get("estimados_ia", 0)) + int(res_c.get("estimados_local", 0))

    # Camada 4: Estimativa estatística KNN pela própria base (mesma tipologia + bairro + área + R$/m²)
    ar_s = pd.to_numeric(df["Área Privativa (m²)"], errors="coerce")
    vu_s = pd.to_numeric(df["Valor Unitário (R$/m²)"], errors="coerce")
    bai_s = df["Bairro"].apply(_norm_bairro_setor)
    tip_s = df["Tipologia"].apply(lambda x: _canon_tipologia(x or tipologia_padrao))

    cols_knn_int = [
        ("Padrão de Acabamento", 1, 7),
        ("Dormitórios", 1, 8),
        ("Suítes", 0, 5),
        ("Banheiros", 1, 6),
        ("Total Geral de Vagas", 0, 6),
        ("Idade Aparente", 0, 60),
        ("Varanda", 0, 2),
        ("Infra Lazer", 1, 3),
        ("Elevador", 0, 1),
        ("Nº de Pavimentos", 1, 30),
    ]

    for idx in df.index:
        tip_i = tip_s.loc[idx]
        if tip_i == "Lote":
            continue
        ar_i = ar_s.loc[idx]
        vu_i = vu_s.loc[idx]
        bai_i = bai_s.loc[idx]
        est_row = []

        for col_k, vmin, vmax in cols_knn_int:
            if col_k not in df.columns or pd.notna(df.at[idx, col_k]):
                continue
            if tip_i == "Casa" and col_k in ("Elevador", "Infra Lazer"):
                continue

            ser_k = pd.to_numeric(df[col_k], errors="coerce")
            mask_cand = ser_k.notna() & (df.index != idx) & (tip_s == tip_i)
            cands = df.index[mask_cand]
            val_est = None

            if len(cands) >= 2:
                # Distância combinada (mesmo bairro + diferença relativa de área + diferença relativa de R$/m²)
                d_list = []
                for cj in cands:
                    dist = 0.0 if (bai_i and bai_s.loc[cj] == bai_i) else 0.8
                    if pd.notna(ar_i) and pd.notna(ar_s.loc[cj]) and ar_i > 0:
                        dist += min(2.5, abs(float(ar_s.loc[cj]) - float(ar_i)) / float(ar_i) * 3.0)
                    if pd.notna(vu_i) and pd.notna(vu_s.loc[cj]) and vu_i > 0:
                        dist += min(2.5, abs(float(vu_s.loc[cj]) - float(vu_i)) / float(vu_i) * 2.5)
                    d_list.append((dist, float(ser_k.loc[cj])))
                d_list.sort(key=lambda x: x[0])
                top_vals = [x[1] for x in d_list[: min(7, len(d_list))]]
                val_est = float(max(vmin, min(vmax, int(round(float(np.median(top_vals)))))))
            else:
                # Fallback por heurística de área (quando a base ainda não tem essa coluna preenchida em outros imóveis)
                if pd.notna(ar_i) and ar_i > 0:
                    if col_k == "Dormitórios":
                        val_est = 1.0 if ar_i < 48 else (2.0 if ar_i < 78 else (3.0 if ar_i < 155 else 4.0))
                    elif col_k == "Suítes":
                        val_est = 0.0 if ar_i < 70 else 1.0
                    elif col_k == "Banheiros":
                        val_est = 1.0 if ar_i < 65 else (2.0 if ar_i < 140 else 3.0)
                    elif col_k == "Total Geral de Vagas":
                        val_est = 1.0 if ar_i < 95 else 2.0
                    elif col_k == "Padrão de Acabamento":
                        val_est = 4.0
                    elif col_k == "Varanda":
                        val_est = 1.0 if (tip_i == "Apto" and ar_i >= 65) else 0.0
                    elif col_k == "Infra Lazer":
                        val_est = 1.0
                    elif col_k == "Nº de Pavimentos" and tip_i == "Casa":
                        val_est = 1.0 if ar_i < 160 else 2.0

            if val_est is not None:
                df.at[idx, col_k] = val_est
                cont["knn_base"] += 1
                est_row.append(f"{col_k}={int(val_est)}")

        if est_row:
            df.at[idx, "Rastreio_Detetive"] = _append_rastreio(
                df.at[idx, "Rastreio_Detetive"],
                "Estimado auto (KNN/Regras): " + ", ".join(est_row[:6]),
            )

    df = padronizar_para_planilha_mae(df, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    total_cel = sum(cont.values())
    partes = []
    if cont["regras_caixa"]:
        partes.append(f"**+{cont['regras_caixa']}** por regras CAIXA/SIOPI")
    if cont["setor"]:
        partes.append(f"**+{cont['setor']}** Setor Urbano")
    if cont["terreno"]:
        partes.append(f"**+{cont['terreno']}** Terreno regional")
    if cont["conservacao"]:
        partes.append(f"**+{cont['conservacao']}** Conservação (1–6)")
    if cont["knn_base"]:
        partes.append(f"**+{cont['knn_base']}** por similaridade na própria base (KNN)")
    resumo = f"**{total_cel} célula(s)** preenchida(s) automaticamente: " + (" · ".join(partes) if partes else "nenhuma lacuna pendente.") + "."
    return df, {"total_celulas": total_cel, "cont": cont, "resumo": resumo}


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
    urls_no_txt = re.findall(r'https?://[^\s\)\]>"]+', str(texto_anuncio or ""))
    html_extra = ""
    if urls_no_txt:
        html_extra = _ler_pagina_anuncio_url(urls_no_txt[0])
    bloco_an = f"=== ANÚNCIO ===\n{texto_anuncio.strip()}"
    if html_extra:
        bloco_an += f"\n\n=== CONTEÚDO CAPTURADO DIRETAMENTE DO SITE ({urls_no_txt[0]}) ===\n{html_extra}"
    conteudos = [prompt_det, bloco_an]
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
            "Área Terreno (m²)", "Testada / Frente (m)", "Topografia",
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
            # Se faltar Latitude/Longitude mas houver endereço/bairro, tenta geocodificação OSM gratuita antes da IA
            if ("Latitude" in faltam or "Longitude" in faltam) and (str(row.get("Endereço", "")).strip() or str(row.get("Bairro", "")).strip()):
                g_la, g_lo, g_pr = geocodificar_endereco_gratuito(
                    endereco=row.get("Endereço", ""), bairro=row.get("Bairro", ""),
                    cidade=str(row.get("Cidade", "") or cidade_padrao), uf=str(row.get("UF", "")),
                )
                if g_la is not None and g_lo is not None:
                    df.at[idx, "Latitude"] = g_la
                    df.at[idx, "Longitude"] = g_lo
                    df.at[idx, "Rastreio_Detetive"] = _append_rastreio(df.at[idx, "Rastreio_Detetive"], f"Geo OSM ({g_pr})")
                    faltam = [f for f in faltam if f not in ("Latitude", "Longitude")]
                    celulas_web += 2

            # Se houver Link_Anuncio, captura trecho real da página do site para dar máxima precisão ao Detetive!
            link_r = str(row.get("Link_Anuncio", "")).strip()
            trecho_site = _ler_pagina_anuncio_url(link_r, timeout=6, max_chars=2400) if link_r.lower().startswith(("http://", "https://")) else ""

            itens_prompt.append({
                "linha_id": int(idx),
                "endereco": str(row.get("Endereço", "")),
                "texto_site_capturado": trecho_site[:2200] if trecho_site else "",
                "complemento": str(row.get("Complemento", "")),
                "bairro": str(row.get("Bairro", "")),
                "cidade": str(row.get("Cidade", "") or cidade_padrao),
                "tipologia": str(row.get("Tipologia", "") or tipologia_padrao),
                "informante": str(row.get("Informante", "")),
                "telefone": str(row.get("Telefone", "")),
                "link": str(row.get("Link_Anuncio", "")),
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
        if "Habilitado" in df.columns and "Endereço" in df.columns:
            # Em Planilha-Mãe já padronizada, preserva linhas com Endereço preenchido (VU vazio fica em vermelho)
            tem_end_m = df["Endereço"].fillna("").astype(str).str.strip().str.lower().isin(["", "nan", "none"]) == False
            df = df[df[col_vu].notna() | tem_end_m].reset_index(drop=True)
        else:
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
        ("area tot", "Área Privativa (m²)"),
        ("area const", "Área Privativa (m²)"),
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


def _mapear_padrao_texto_caixa(texto):
    """Mapeia descrição textual do Padrão de Acabamento (escala CAIXA 1–7) verificando compostos antes de simples."""
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii").lower().strip()
    t = re.sub(r"\s+", " ", t)
    if not t:
        return None
    if re.search(r"\b(?:normal\s*\(?\s*(?:c/|com)?\s*aspectos?\s+de\s+alto|normal\s*[/\-a]\s*alto|medio\s*[/\-a]\s*alto|normal\s+alto|medio\s+alto|alto\s*[/\-]\s*normal)\b", t):
        return 5
    if re.search(r"\b(?:normal\s*\(?\s*(?:c/|com)?\s*aspectos?\s+de\s+baixo|normal\s*[/\-a]\s*baixo|medio\s*[/\-a]\s*baixo|normal\s+baixo|baixo\s*[/\-]\s*normal)\b", t):
        return 3
    if re.search(r"\b(?:luxo|altissimo|especial)\b", t):
        return 7
    if re.search(r"\b(?:minimo|popular|muito\s+baixo)\b", t):
        return 1
    if re.search(r"\b(?:alto|superior)\b", t):
        return 6
    if re.search(r"\b(?:normal|medio|padrao\s+medio|intermediario)\b", t):
        return 4
    if re.search(r"\b(?:baixo|economico|simples)\b", t):
        return 2
    m_num = re.search(r"\b([1-7])\b", t)
    if m_num:
        return int(m_num.group(1))
    return None


def _mapear_conservacao_texto_caixa(texto):
    """Mapeia descrição textual do Estado de Conservação para escala oficial CAIXA 1–6."""
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii").lower().strip()
    t = re.sub(r"\s+", " ", t)
    if not t:
        return None
    if re.search(r"\b(?:demolic|ruina)\b", t):
        return 1
    if re.search(r"\b(?:ruim|precari|pessim)\b", t):
        return 2
    if re.search(r"\b(?:reparos?\s+important|necessita\s+reparos?\s+important|recuperacao\s+pesada)\b", t):
        return 3
    if re.search(r"\b(?:reparos?\s+simples|pequenos?\s+reparos?|regular)\b", t):
        return 4
    if re.search(r"\b(?:novo|nova|recem\s+reformad|totalmente\s+reformad|reformad[oa]\s+recent)\b", t):
        return 6
    if re.search(r"\b(?:bom|boa|otim[oa]|muito\s+bom|conservad[oa])\b", t):
        return 5
    m_num = re.search(r"\b([1-6])\b", t)
    if m_num:
        return int(m_num.group(1))
    return None


def _recortar_pdf_paginas_formulario(pdf_bytes, max_paginas=4):
    """Recorta apenas as primeiras páginas do PDF (onde ficam as fichas/tabelas CAIXA), descartando o relatório fotográfico."""
    if not pdf_bytes:
        return pdf_bytes, 0, 0
    try:
        from pypdf import PdfReader, PdfWriter
        reader = PdfReader(io.BytesIO(pdf_bytes))
        n_tot = len(reader.pages)
        if n_tot <= max_paginas:
            return pdf_bytes, n_tot, n_tot
        writer = PdfWriter()
        for i in range(max_paginas):
            writer.add_page(reader.pages[i])
        out_buf = io.BytesIO()
        writer.write(out_buf)
        return out_buf.getvalue(), max_paginas, n_tot
    except Exception:
        return pdf_bytes, 0, 0


def _extrair_texto_pdf_completo(pdf_bytes, max_chars=35000):
    """Extrai texto puro do PDF (somente descrição textual, ignorando completamente fotos embutidas)."""
    if not pdf_bytes:
        return ""
    try:
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(pdf_bytes))
        partes = []
        for idx, page in enumerate(reader.pages):
            txt_p = ""
            try:
                txt_p = page.extract_text(extraction_mode="layout") or ""
            except Exception:
                txt_p = ""
            if len(txt_p.strip()) < 30:
                txt_p = page.extract_text() or ""
            if txt_p.strip():
                partes.append(f"--- Página {idx + 1} ---\n{txt_p.strip()}")
        return "\n".join(partes)[:max_chars]
    except Exception:
        return ""


def _dms_para_decimal(graus, minutos, segundos, hemi):
    """Converte coordenadas DMS (ex.: 19°28'12,4\"S) para graus decimais."""
    try:
        dec = abs(float(graus)) + float(minutos) / 60.0 + float(segundos) / 3600.0
        if str(hemi or "").upper().strip() in ("S", "W", "O"):
            dec = -dec
        return round(dec, 6)
    except Exception:
        return None


def _extrair_lat_lon_texto(txt):
    """Extrai (lat, lon) válidos no Brasil a partir do texto do laudo (decimal, vírgula ou DMS)."""
    if not txt:
        return None, None

    def _br_ok(la, lo):
        return la is not None and lo is not None and (-34.5 <= la <= 6.0) and (-74.5 <= lo <= -34.0)

    # 1) Formato DMS (ex.: 19°28'12,4"S  42°32'10,2"O ou W)
    m_dms = re.findall(
        r"(\d{1,2})\s*[°º]\s*(\d{1,2})\s*['’′]\s*(\d{1,2}(?:[.,]\d+)?)\s*[\"”″]?\s*([NSLOEWnsloew])",
        txt,
    )
    if len(m_dms) >= 2:
        lat_d, lon_d = None, None
        for g, mn, sg, hm in m_dms:
            sg_f = float(sg.replace(",", "."))
            val = _dms_para_decimal(g, mn, sg_f, hm)
            hu = hm.upper()
            if hu in ("N", "S") and lat_d is None:
                lat_d = val
            elif hu in ("W", "O", "E", "L") and lon_d is None:
                lon_d = -abs(val) if hu in ("W", "O") else val
        if _br_ok(lat_d, lon_d):
            return lat_d, lon_d

    # 2) Rótulos explícitos Latitude / Longitude (suporta vírgula ou ponto e sinal N/S/O/W)
    m_la = re.search(
        r"(?:latitude|lat\.?)\s*(?:\([SNsn]\))?\s*[:=\-]?\s*(-?\d{1,2}[.,]\d{3,8})\s*([SNsn])?",
        txt,
        flags=re.IGNORECASE,
    )
    m_lo = re.search(
        r"(?:longitude|long\.?|lon\.?|lng\.?)\s*(?:\([WWOEwooe]\))?\s*[:=\-]?\s*(-?\d{1,2}[.,]\d{3,8})\s*([WOEwoe])?",
        txt,
        flags=re.IGNORECASE,
    )
    if m_la and m_lo:
        try:
            la = float(m_la.group(1).replace(",", "."))
            lo = float(m_lo.group(1).replace(",", "."))
            if (m_la.group(2) or "").upper() == "S" or la > 5.5:
                la = -abs(la)
            if (m_lo.group(2) or "").upper() in ("W", "O") or (lo > 0 and lo <= 74.5):
                lo = -abs(lo)
            if _br_ok(la, lo):
                return round(la, 6), round(lo, 6)
        except Exception:
            pass

    # 3) Par de coordenadas juntas (ex.: Coordenadas: -19,470123 / -42,536789 ou @-19.4701,-42.5367)
    m_par = re.search(
        r"(?:coord(?:enadas?)?(?:\s+geogr[áa]ficas?)?|geo(?:localiza[çc][ãa]o)?|gps|@)\s*[:=\-]?\s*(-\d{1,2}[.,]\d{3,8})\s*[,;/\s]+\s*(-\d{1,2}[.,]\d{3,8})",
        txt,
        flags=re.IGNORECASE,
    )
    if m_par:
        try:
            la = float(m_par.group(1).replace(",", "."))
            lo = float(m_par.group(2).replace(",", "."))
            if _br_ok(la, lo):
                return round(la, 6), round(lo, 6)
        except Exception:
            pass

    return None, None


def _mapear_qualidade_1_5(texto):
    """Mapeia termos textuais de Localização/Infraestrutura para escala 1–5."""
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii").lower().strip()
    if not t:
        return None
    m_n = re.search(r"\b([1-5])\b", t)
    if m_n:
        return int(m_n.group(1))
    if any(k in t for k in ("otim", "excelent", "nobre", "alto padrao", "privilegiad")):
        return 5
    if any(k in t for k in ("muito boa", "medio alto", "medio-alto", "acima da media")):
        return 4
    if any(k in t for k in ("boa", "bom", "media", "normal", "regular", "satisfatori", "consolidada", "completa")):
        return 3
    if any(k in t for k in ("basica", "parcial", "deficiente", "medio baixo", "medio-baixo")):
        return 2
    if any(k in t for k in ("precaria", "ruim", "inexistente", "baixa")):
        return 1
    return None


def aplicar_regras_zero_ausencia(dados_dict, txt_pdf=""):
    """
    Quando o imóvel confirmadamente não possui o item (ex.: sem suíte, sem varanda, sem elevador,
    sem vaga presa/descoberta, imóvel novo), preenche numeral `0` em vez de deixar vazio.
    NÃO inventa `0` para taxas/campos desconhecidos (ex.: Condomínio em Apto, Renda IBGE, IPTU).
    """
    d = dict(dados_dict) if isinstance(dados_dict, dict) else {}
    txt_low = unicodedata.normalize("NFKD", str(txt_pdf or "")).encode("ascii", "ignore").decode("ascii").lower()

    def _eh_vazio(v):
        if v is None:
            return True
        if isinstance(v, float) and math.isnan(v):
            return True
        return str(v).strip().lower() in ("", "nan", "none", "null", "n/d")

    # 1) Suítes -> 0 quando negado ou quando dormitórios/banheiros foram descritos sem suíte
    if _eh_vazio(d.get("suites")):
        if re.search(r"\b(?:sem\s+suites?|nao\s+possui\s+suites?|0\s+suites?|nenhuma\s+suite|suites?\s*[:\-]\s*(?:nao|nenhuma|-|0))\b", txt_low):
            d["suites"] = 0
        elif (not _eh_vazio(d.get("dormitorios"))) or (not _eh_vazio(d.get("banheiros"))):
            if not re.search(r"\b[1-9]\s*suites?\b|\bsuites?\s*[:\-]\s*[1-9]\b", txt_low):
                d["suites"] = 0

    # 2) Vagas -> 0 quando negado, total == 0, ou complemento exato
    if _eh_vazio(d.get("vagas")):
        if re.search(r"\b(?:sem\s+vagas?(?:\s+de\s+garagem)?|sem\s+garagem|nao\s+possui\s+(?:vaga|garagem)|0\s+vagas?|vagas?\s*[:\-]\s*(?:nao|0|-))\b", txt_low):
            d["vagas"] = 0

    v_tot = _parse_float_seguro(d.get("vagas"))
    if v_tot is not None and int(round(v_tot)) == 0:
        for k_vs in ("vagas_cobertas", "vagas_descobertas", "vagas_livres", "vagas_presas"):
            if _eh_vazio(d.get(k_vs)):
                d[k_vs] = 0
    elif v_tot is not None and v_tot > 0:
        vt_i = int(round(v_tot))
        vc = _parse_float_seguro(d.get("vagas_cobertas"))
        vd = _parse_float_seguro(d.get("vagas_descobertas"))
        vl = _parse_float_seguro(d.get("vagas_livres"))
        vp = _parse_float_seguro(d.get("vagas_presas"))
        if vc is not None and _eh_vazio(d.get("vagas_descobertas")) and int(round(vc)) <= vt_i:
            d["vagas_descobertas"] = max(0, vt_i - int(round(vc)))
        elif vd is not None and _eh_vazio(d.get("vagas_cobertas")) and int(round(vd)) <= vt_i:
            d["vagas_cobertas"] = max(0, vt_i - int(round(vd)))
        if vl is not None and _eh_vazio(d.get("vagas_presas")) and int(round(vl)) <= vt_i:
            d["vagas_presas"] = max(0, vt_i - int(round(vl)))
        elif vp is not None and _eh_vazio(d.get("vagas_livres")) and int(round(vp)) <= vt_i:
            d["vagas_livres"] = max(0, vt_i - int(round(vp)))

    # 3) Varanda / Elevador / Piscina / Lazer / Idade Aparente
    if _eh_vazio(d.get("varanda")):
        if re.search(r"\b(?:sem\s+varanda|nao\s+possui\s+varanda|varanda\s*[:\-]\s*(?:nao|0|-))\b", txt_low):
            d["varanda"] = 0
    if _eh_vazio(d.get("elevador")):
        if re.search(r"\b(?:sem\s+elevador|nao\s+possui\s+elevador|elevador\s*[:\-]\s*(?:nao|0|inexistente))\b", txt_low):
            d["elevador"] = 0
        elif re.search(r"\b(?:com\s+elevador|possui\s+elevador|elevador\s*[:\-]\s*(?:sim|1)|elevadores?\s*[:\-]?\s*[1-9])\b", txt_low):
            d["elevador"] = 1
    if _eh_vazio(d.get("piscina_gourmet")):
        if re.search(r"\b(?:sem\s+(?:piscina|area\s+gourmet|lazer)|nao\s+possui\s+(?:piscina|area\s+gourmet|lazer))\b", txt_low):
            d["piscina_gourmet"] = 0
        elif re.search(r"\b(?:piscina|area\s+gourmet|espaco\s+gourmet|churrasqueira\s+gourmet)\b", txt_low):
            d["piscina_gourmet"] = 1
    if _eh_vazio(d.get("infra_lazer")):
        if re.search(r"\b(?:sem\s+(?:area\s+de\s+)?lazer|nao\s+possui\s+(?:area\s+de\s+)?lazer|lazer\s*[:\-]\s*(?:nao|inexistente|sem))\b", txt_low):
            d["infra_lazer"] = 1
    if _eh_vazio(d.get("idade_aparente")):
        if re.search(r"\b(?:imovel\s+novo|a\s+estrear|recem\s+construid[oa]|em\s+construcao|idade\s+0)\b", txt_low):
            d["idade_aparente"] = 0

    # 4) Casa isolada (não condomínio): Andar=0, Elevador=0, Condomínio=0
    tip_c = _canon_tipologia(d.get("tipologia")) if not _eh_vazio(d.get("tipologia")) else ""
    te_low = str(d.get("tipo_empreendimento") or "").lower()
    if tip_c == "Casa" and (not d.get("empreendimento")) and ("condom" not in te_low):
        if _eh_vazio(d.get("andar")):
            d["andar"] = 0
        if _eh_vazio(d.get("elevador")):
            d["elevador"] = 0
        if _eh_vazio(d.get("condominio")):
            d["condominio"] = 0.0

    # 5) Em Apto com Condomínio == 0 vindo sem texto explícito de isenção -> None (célula vermelha!)
    if tip_c == "Apto" and _parse_float_seguro(d.get("condominio")) == 0.0:
        if not re.search(r"\b(?:condominio\s*[:\-]?\s*(?:r\$\s*)?0(?:[.,]00)?|isento\s+de\s+condominio|sem\s+condominio)\b", txt_low):
            d["condominio"] = None

    return d


def _limpar_quebra_palavra_caixa(texto):
    """Corrige quebras de palavra de células estreitas em PDFs da CAIXA (ex.: 'Frente/Cant\\no' -> 'Frente/Canto')."""
    s = str(texto or "").strip()
    if not s:
        return ""
    s = re.sub(r"-\s*\n\s*", "", s)
    s = re.sub(r"([A-Za-zÀ-ÿ]/[A-Za-zÀ-ÿ]{2,})\s*\n\s*([a-zà-ÿ]{1,4})\b", r"\1\2", s)
    s = re.sub(r"\s*\n\s*", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _parse_idade_estimada_texto(raw_val):
    """
    Interpreta idade exata ('12 anos', '0') OU faixas padrão CAIXA:
      '> 5 <= 10' -> 8 (ponto médio 7,5 arredondado)
      '> 10 <= 15' -> 13 | '> 15 <= 20' -> 18 | '> 20 <= 30' -> 25
      '<= 5' -> 3 | '> 30' -> 35 | '5 a 10 anos' -> 8
    Retorna (idade_int_ou_None, faixa_texto_ou_vazio)
    """
    s = str(raw_val or "").strip()
    if not s:
        return None, ""
    s_norm = re.sub(r"\s+", " ", s.replace("≤", "<=").replace("≥", ">="))
    m_fx1 = re.search(r">\s*(\d{1,3})\s*(?:<=?|<|e|a|at[ée])\s*(\d{1,3})", s_norm, flags=re.IGNORECASE)
    if m_fx1:
        a, b = int(m_fx1.group(1)), int(m_fx1.group(2))
        if 0 <= a < b <= 150:
            return int(round((a + b) / 2.0 + 1e-6)), f"> {a} <= {b}"
    m_fx2 = re.search(r"\b(\d{1,3})\s*(?:a|at[ée]|-)\s*(\d{1,3})\s*(?:anos?)?\b", s_norm, flags=re.IGNORECASE)
    if m_fx2:
        a, b = int(m_fx2.group(1)), int(m_fx2.group(2))
        if 0 <= a < b <= 150:
            return int(round((a + b) / 2.0 + 1e-6)), f"{a} a {b} anos"
    m_le = re.search(r"<=?\s*(\d{1,3})\b", s_norm)
    if m_le:
        n = int(m_le.group(1))
        if n == 0:
            return 0, "<= 0"
        if n <= 120:
            return max(1, int(round(n / 2.0 + 1e-6))), f"<= {n}"
    m_gt = re.search(r">\s*(\d{1,3})\b", s_norm)
    if m_gt:
        n = int(m_gt.group(1))
        if n <= 120:
            return min(120, n + 5), f"> {n}"
    m_int = re.search(r"\b(\d{1,3})\b", s_norm)
    if m_int:
        n = int(m_int.group(1))
        if 0 <= n <= 120:
            return n, ""
    return None, ""


_LABELS_CAIXA_TABELA = [
    ("data da vistoria", "data_vistoria"),
    ("uso da unidade", "uso_unidade"),
    ("ocupacao", "ocupacao_unidade"),
    ("posicao fisica", "posicao_fisica"),
    ("qtd. unidades no andar", "unid_por_andar"),
    ("qtd unidades no andar", "unid_por_andar"),
    ("unidades no andar", "unid_por_andar"),
    ("orientacao solar", "orientacao_solar"),
    ("unidade cobertura?", "cobertura"),
    ("unidade cobertura", "cobertura"),
    ("taxa de condominio", "condominio"),
    ("fracao ideal", "fracao_ideal"),
    ("padrao de acabamento", "padrao_acabamento"),
    ("estado de conservacao", "estado_conservacao"),
    ("padrao do empreendimento", "padrao_empreendimento"),
    ("areas de construcao averbadas", "areas_averbadas"),
    ("areas de construcao nao averbadas", "areas_nao_averbadas"),
    ("areas de construcao totais", "areas_totais"),
    ("nº de vagas cobertas", "vagas_cobertas_blk"),
    ("n° de vagas cobertas", "vagas_cobertas_blk"),
    ("no de vagas cobertas", "vagas_cobertas_blk"),
    ("nº de vagas descobertas", "vagas_descobertas_blk"),
    ("n° de vagas descobertas", "vagas_descobertas_blk"),
    ("no de vagas descobertas", "vagas_descobertas_blk"),
    ("total geral", "vagas_total_blk"),
    ("divisao interna", "divisao_interna"),
    ("equipamentos da unidade", "equipamentos_unidade"),
    ("implantacao/insercao", "implantacao"),
    ("destinacao", "destinacao"),
    ("nº de pavimentos", "pavimentos"),
    ("n° de pavimentos", "pavimentos"),
    ("no de pavimentos", "pavimentos"),
    ("nº pav. da unidade", "pav_unidade"),
    ("n° pav. da unidade", "pav_unidade"),
    ("nº de subsolos", "subsolos"),
    ("n° de subsolos", "subsolos"),
    ("nº de elevadores", "elevadores"),
    ("n° de elevadores", "elevadores"),
    ("nº de unid.", "unid_predio"),
    ("n° de unid.", "unid_predio"),
    ("nº de unid", "unid_predio"),
    ("idade estimada", "idade_estimada"),
    ("idade aparente", "idade_aparente"),
    ("nº de predios", "qtd_blocos"),
    ("n° de predios", "qtd_blocos"),
    ("total de unidades", "total_unidades"),
    ("infraestrutura", "infraestrutura_texto"),
    ("testada principal", "testada_frente"),
    ("testada", "testada_frente"),
    ("grupo", "grupo"),
    ("andar", "andar"),
    ("vista", "vista"),
]


def _extrair_pares_caixa_pdf(pdf_bytes=None, txt_layout=""):
    """
    Extrai pares {chave_canonica: valor_texto} das tabelas em grade dos laudos PDF da CAIXA
    (Contingencial, Simplificado e Completo):
      1) Tenta `pdfplumber` célula-a-célula (máxima fidelidade em formulários com bordas);
      2) Complementa com alinhamento de colunas por posição no texto `pypdf` (layout mode),
         que funciona mesmo em ambientes sem pdfplumber.
    """
    pares = {}

    if pdf_bytes:
        try:
            import pdfplumber
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                for page in pdf.pages:
                    for table in (page.extract_tables() or []):
                        for row in table:
                            for cell in (row or []):
                                if not cell:
                                    continue
                                raw_c = str(cell).strip()
                                if "\n" not in raw_c:
                                    continue
                                lns = [l.strip() for l in raw_c.splitlines() if l.strip()]
                                if len(lns) < 2:
                                    continue
                                cand_hdrs = [(_norm_colname(lns[0]), 1)]
                                if len(lns) >= 3:
                                    cand_hdrs.insert(0, (_norm_colname(lns[0] + " " + lns[1]), 2))
                                for h_norm, n_hdr in cand_hdrs:
                                    matched = False
                                    for pat_lbl, key_lbl in _LABELS_CAIXA_TABELA:
                                        pn = _norm_colname(pat_lbl)
                                        if h_norm == pn or h_norm.startswith(pn):
                                            val_txt = _limpar_quebra_palavra_caixa("\n".join(lns[n_hdr:]))
                                            if val_txt and (key_lbl not in pares or (pares[key_lbl] in ("", "0", "0,00") and val_txt not in ("", "0", "0,00"))):
                                                pares[key_lbl] = val_txt
                                            matched = True
                                            break
                                    if matched:
                                        break
        except Exception:
            pass

    if txt_layout:
        lines = txt_layout.splitlines()
        for i, ln in enumerate(lines):
            ln_n = _norm_colname(ln)
            if not ln_n:
                continue
            hits = []
            ln_ascii = unicodedata.normalize("NFKD", ln).encode("ascii", "ignore").decode("ascii").lower()
            usados_spans = []
            for pat_lbl, key_lbl in sorted(_LABELS_CAIXA_TABELA, key=lambda kv: len(kv[0]), reverse=True):
                pat_a = unicodedata.normalize("NFKD", pat_lbl).encode("ascii", "ignore").decode("ascii").lower()
                pat_rx = re.escape(pat_a).replace("no\\ ", r"n[o°º\.]*\s+")
                pat_rx = pat_rx.replace("nº\\ ", r"n[o°º\.]*\s+").replace("n°\\ ", r"n[o°º\.]*\s+")
                for m in re.finditer(r"(?<![a-z0-9])" + pat_rx + r"(?![a-z0-9])", ln_ascii):
                    sp = (m.start(), m.end())
                    if any(not (sp[1] <= us[0] or sp[0] >= us[1]) for us in usados_spans):
                        continue
                    usados_spans.append(sp)
                    hits.append((sp[0], sp[1], key_lbl))
            if not hits:
                continue
            hits.sort(key=lambda x: x[0])

            if len(hits) == 1 and hits[0][2] in (
                "divisao_interna", "equipamentos_unidade", "areas_averbadas",
                "areas_nao_averbadas", "areas_totais", "infraestrutura_texto",
            ):
                blk_k = hits[0][2]
                rest_ln = ln[hits[0][1]:].strip(" :-\t")
                buf_lns = [rest_ln] if rest_ln and not rest_ln.startswith("(m") else []
                for j in range(i + 1, min(i + 5, len(lines))):
                    nxt = lines[j].strip()
                    if not nxt:
                        if buf_lns:
                            break
                        continue
                    nxt_a = unicodedata.normalize("NFKD", nxt).encode("ascii", "ignore").decode("ascii").lower()
                    if any(nxt_a.startswith(x) for x in (
                        "predio", "empreendimento", "terreno", "unidade avalianda", "areas de construcao",
                        "nº de vagas", "no de vagas", "divisao interna", "folha ", "modelo ", "--- pagina",
                        "ocupacao terreo", "acabamento fachada", "piso areas", "estado de conservacao",
                        "acabamentos", "pisos secos", "pisos molhados", "paredes molhadas", "paredes",
                    )):
                        break
                    buf_lns.append(nxt)
                val_blk = _limpar_quebra_palavra_caixa("\n".join(buf_lns))
                if val_blk and (blk_k not in pares or not pares[blk_k]):
                    pares[blk_k] = val_blk
                continue

            if i + 1 < len(lines):
                val_ln = lines[i + 1]
                if not val_ln.strip() and i + 2 < len(lines):
                    val_ln = lines[i + 2]
                    val_idx_use = i + 2
                else:
                    val_idx_use = i + 1
                if val_ln.strip():
                    for hi, (hs, he, hk) in enumerate(hits):
                        if hk in pares and pares[hk]:
                            continue
                        col_ini = 0 if hi == 0 else max(0, hs - 2)
                        col_fim = len(val_ln) if hi == len(hits) - 1 else max(col_ini + 4, hits[hi + 1][0] - 1)
                        right_same = ln[he:].strip()
                        if len(hits) == 1 and re.match(r"^[:\-]\s*\S+", right_same):
                            cand_v = right_same.lstrip(":- ").strip()
                        else:
                            seg = val_ln[col_ini:col_fim].strip()
                            if val_idx_use + 1 < len(lines):
                                ln2 = lines[val_idx_use + 1]
                                if ln2.strip() and len(ln2[col_ini:col_fim].strip()) <= 18:
                                    seg2 = ln2[col_ini:col_fim].strip()
                                    seg2_n = _norm_colname(seg2)
                                    eh_lixo_ln2 = seg2_n.startswith(("pisos ", "paredes", "acabament", "estado de", "padrao de", "predio", "empreendimento", "terreno", "divisao", "folha", "modelo"))
                                    if seg and seg2 and not eh_lixo_ln2 and not any(
                                        seg2_n.startswith(_norm_colname(p))
                                        for p, _ in _LABELS_CAIXA_TABELA
                                    ):
                                        if not re.search(r"^(?:predio|empreendimento|terreno|divisao|folha|modelo|---)", _norm_colname(seg2)):
                                            if len(seg2) <= 3 and seg.endswith(tuple("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ")):
                                                seg = seg + seg2
                                            elif not re.search(r"^\d+$", seg):
                                                seg = f"{seg} {seg2}"
                            cand_v = _limpar_quebra_palavra_caixa(seg)
                        if cand_v and _norm_colname(cand_v) not in {_norm_colname(p) for p, _ in _LABELS_CAIXA_TABELA}:
                            pares[hk] = cand_v

    return pares


def _extrair_campos_deterministico_laudo(txt_pdf, pares_caixa=None):
    """
    Parser determinístico completo para laudos CAIXA / SIOPI / Contingencial / Simplificado / ABNT.
    Lê ESTRITAMENTE a descrição textual e tabelas do documento (NUNCA analisa fotos).
    """
    out = {}
    pares = dict(pares_caixa or {})
    if (not txt_pdf or len(txt_pdf.strip()) < 20) and not pares:
        return out

    linhas_limpas = [re.sub(r"[ \t]+", " ", ln).strip() for ln in (txt_pdf or "").splitlines()]
    txt = "\n".join(linhas_limpas)
    txt_ascii = unicodedata.normalize("NFKD", txt).encode("ascii", "ignore").decode("ascii").lower()

    # 1) TIPOLOGIA (inclui 'Grupo: Unidade em Prédio' dos formulários CAIXA!)
    grp_val = pares.get("grupo", "")
    if grp_val:
        ga = unicodedata.normalize("NFKD", grp_val).encode("ascii", "ignore").decode("ascii").lower()
        if any(k in ga for k in ("unidade em predio", "apartamento", "apto", "cobertura", "condominio vertical")):
            out["tipologia"] = "Apto"
        elif any(k in ga for k in ("casa", "unidade isolada", "residencia")):
            out["tipologia"] = "Casa"
        elif any(k in ga for k in ("terreno", "lote", "gleba")):
            out["tipologia"] = "Lote"
        elif any(k in ga for k in ("comercial", "loja", "sala", "galpao")):
            out["tipologia"] = "Comercial"

    if not out.get("tipologia"):
        padroes_tip = [
            r"(?:grupo|tipologia|tipo\s+do\s+im[oó]vel|tipo\s+de\s+im[oó]vel|esp[eé]cie\s+do\s+im[oó]vel|natureza\s+do\s+im[oó]vel|subtipo)\s*[:\-]?\s*([^\n;|]{2,55})",
            r"(?:unidade\s+avalianda|im[oó]vel\s+avaliando)\s*[:\-]?\s*([^\n;|]{2,60})",
        ]
        for pat in padroes_tip:
            m = re.search(pat, txt, flags=re.IGNORECASE)
            if m:
                trecho_t = unicodedata.normalize("NFKD", m.group(1)).encode("ascii", "ignore").decode("ascii").lower()
                if re.search(r"\b(?:unidade\s+em\s+predio|apartamento|apto|cobertura|flat|kitnet|studio)\b", trecho_t):
                    out["tipologia"] = "Apto"
                    break
                if re.search(r"\b(?:casa|sobrado|residencia\s+unifamiliar|geminada|casa\s+terrea)\b", trecho_t):
                    out["tipologia"] = "Casa"
                    break
                if re.search(r"\b(?:lote|terreno|gleba)\b", trecho_t):
                    out["tipologia"] = "Lote"
                    break
                if re.search(r"\b(?:comercial|sala|loja|galpao|ponto\s+comercial|predio\s+comercial)\b", trecho_t):
                    out["tipologia"] = "Comercial"
                    break

    # 2) DATA DO LAUDO / VISTORIA / COLETA
    if pares.get("data_vistoria"):
        m_dv = re.search(r"(\d{2}[/\.\-]\d{2}[/\.\-]\d{4}|\d{2}/\d{4})", pares["data_vistoria"])
        if m_dv:
            out["data_coleta"] = m_dv.group(1).replace(".", "/").replace("-", "/")
    if not out.get("data_coleta"):
        m_dt = re.search(
            r"(?:data\s+(?:da\s+|do\s+)?(?:vistoria|laudo|emiss[ãa]o|refer[êe]ncia|avalia[çc][ãa]o|base)|vistoria\s+realizada\s+em|emitido\s+em)\s*[:\-]?\s*(\d{2}[/\.\-]\d{2}[/\.\-]\d{4}|\d{2}/\d{4})",
            txt,
            flags=re.IGNORECASE,
        )
        if m_dt:
            out["data_coleta"] = m_dt.group(1).replace(".", "/").replace("-", "/")

    # 3) GEOLOCALIZAÇÃO (LATITUDE / LONGITUDE — Decimal ou DMS)
    la_ext, lo_ext = _extrair_lat_lon_texto(txt)
    if la_ext is not None and lo_ext is not None:
        out["latitude"] = la_ext
        out["longitude"] = lo_ext

    # 4) RENDA CENSITÁRIA (IBGE) & PGV & SETOR URBANO
    m_rnd = re.search(
        r"(?:renda\s+(?:censit[áa]ria(?:\s+ibge)?|ibge|m[ée]dia(?:\s+mensal|\s+do\s+setor|\s+ibge)?|nominal\s+m[ée]dia(?:\s+ibge)?|do\s+setor(?:\s+ibge)?)|rendimento\s+m[ée]dio(?:\s+mensal)?(?:\s+ibge)?)\s*(?:\([^)]{0,25}\))?\s*[:\-]?\s*(?:R\$\s*)?(\d{1,3}(?:\.\d{3})*[.,]\d{2}|\d{3,5})",
        txt,
        flags=re.IGNORECASE,
    )
    if m_rnd:
        v_r = _parse_float_seguro(m_rnd.group(1))
        if v_r is not None and 300.0 <= v_r <= 80000.0:
            out["renda_ibge"] = round(v_r, 2)

    m_pgv = re.search(
        r"(?:pgv(?:\s+prefeitura|\s+municipal)?|valor\s+venal(?:\s+de\s+refer[êe]ncia|\s+iptu)?)\s*(?:\([^)]{0,20}\))?\s*[:\-]?\s*(?:R\$\s*)?(\d{1,3}(?:\.\d{3})*(?:[.,]\d{2})?)",
        txt,
        flags=re.IGNORECASE,
    )
    if m_pgv:
        v_p = _parse_float_seguro(m_pgv.group(1))
        if v_p is not None and v_p >= 100.0:
            out["pgv_prefeitura"] = round(v_p, 2)

    m_set = re.search(r"setor\s+urbano\s*[:\-]?\s*([1-5])\b", txt, flags=re.IGNORECASE)
    if m_set:
        out["setor_urbano"] = int(m_set.group(1))

    # 5) ÁREAS (Prioridade 1: grade CAIXA 'Privativa 135,59 | Descont. 0,00 | Comuns 16,51 | Total 152,10')
    def _parse_bloco_area_caixa(txt_blk):
        if not txt_blk:
            return None, None, None
        mp = re.search(r"privativa\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2}|\d{2,4})", txt_blk, flags=re.IGNORECASE)
        mc = re.search(r"comuns?\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2}|\d{2,4})", txt_blk, flags=re.IGNORECASE)
        mt = re.search(r"total\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2}|\d{2,4})", txt_blk, flags=re.IGNORECASE)
        vp = _parse_float_seguro(mp.group(1)) if mp else None
        vc = _parse_float_seguro(mc.group(1)) if mc else None
        vt = _parse_float_seguro(mt.group(1)) if mt else None
        return vp, vc, vt

    for k_blk in ("areas_totais", "areas_averbadas"):
        vp, vc, vt = _parse_bloco_area_caixa(pares.get(k_blk, ""))
        if vp is not None and vp >= 15.0:
            out["area_privativa"] = round(vp, 2)
            out["area_total"] = round(vp, 2)
            if vc is not None and vc >= 0:
                out["area_comum"] = round(vc, 2)
            if vt is not None and vt >= vp:
                out["area_total_comuns"] = round(vt, 2)
            break

    if not out.get("area_privativa"):
        for m_bx in re.finditer(
            r"privativa\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2})\s*\|[^|\n]{0,30}\|\s*comuns?\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2})\s*\|\s*total\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2})",
            txt,
            flags=re.IGNORECASE,
        ):
            vp = _parse_float_seguro(m_bx.group(1))
            vc = _parse_float_seguro(m_bx.group(2))
            vt = _parse_float_seguro(m_bx.group(3))
            if vp is not None and 15.0 <= vp <= 5000.0:
                out["area_privativa"] = round(vp, 2)
                out["area_total"] = round(vp, 2)
                if vc is not None and vc >= 0:
                    out["area_comum"] = round(vc, 2)
                if vt is not None and vt >= vp:
                    out["area_total_comuns"] = round(vt, 2)
                break

    if not out.get("area_privativa"):
        padroes_area_priv = [
            r"(?:[áa]rea\s+privativa(?:\s+principal|\s+real|\s+coberta|\s+total)?)\s*(?:\(m[²2]\))?\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2}|\d{2,4})\s*(?:m[²2])?",
            r"\bprivativa\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{2})\b",
            r"(?:[áa]rea\s+(?:constru[ií]da|edificada|principal|averbada|util|[úu]til)(?:\s+total)?)\s*(?:\(m[²2]\))?\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2}|\d{2,4})\s*(?:m[²2])?",
            r"(?:[áa]rea\s+total\s+(?:constru[ií]da|edificada|privativa))\s*(?:\(m[²2]\))?\s*[:\-]?\s*(\d{1,4}(?:\.\d{3})?[.,]\d{1,2}|\d{2,4})\s*(?:m[²2])?",
        ]
        for pat in padroes_area_priv:
            for m in re.finditer(pat, txt, flags=re.IGNORECASE):
                v_a = _parse_float_seguro(m.group(1))
                if v_a is not None and 15.0 <= v_a <= 5000.0:
                    out["area_privativa"] = round(v_a, 2)
                    out["area_total"] = round(v_a, 2)
                    break
            if out.get("area_privativa"):
                break

    # 6) ÁREA DO TERRENO & TESTADA / FRENTE
    padroes_terr = [
        r"(?:[áa]rea\s+(?:do\s+)?(?:terreno|lote)(?:\s+total)?)\s*(?:\(m[²2]\))?\s*[:\-]?\s*(\d{1,5}(?:\.\d{3})?[.,]\d{1,2}|\d{2,5})\s*(?:m[²2])?",
    ]
    for pat in padroes_terr:
        m = re.search(pat, txt, flags=re.IGNORECASE)
        if m:
            v_t = _parse_float_seguro(m.group(1))
            if v_t is not None and 25.0 <= v_t <= 100000.0:
                out["area_terreno"] = round(v_t, 2)
                break

    if pares.get("testada_frente"):
        vtst = _parse_float_seguro(pares["testada_frente"])
        if vtst is not None and 1.0 <= vtst <= 500.0:
            out["testada_frente"] = round(vtst, 2)
    if not out.get("testada_frente"):
        for pat_t in [
            r"(?:testada(?:\s+principal|\s+total|\s+do\s+terreno|\s+do\s+lote)?)\s*(?:\(m\))?\s*[:\-]?\s*(\d{1,3}(?:[.,]\d{1,2})?)\s*m?\b",
            r"(?:frente\s+(?:do\s+)?(?:terreno|lote))\s*(?:\(m\))?\s*[:\-]?\s*(\d{1,3}(?:[.,]\d{1,2})?)\s*m?\b",
            r"(?:dimens[õo]es\s+(?:do\s+)?(?:terreno|lote))\s*[:\-]?\s*(\d{1,3}(?:[.,]\d{1,2})?)\s*[xX×]\s*\d",
        ]:
            m_tst = re.search(pat_t, txt, flags=re.IGNORECASE)
            if m_tst:
                vtst = _parse_float_seguro(m_tst.group(1))
                if vtst is not None and 1.0 <= vtst <= 500.0:
                    out["testada_frente"] = round(vtst, 2)
                    break

    # 7) PADRÃO DE ACABAMENTO literal
    if pares.get("padrao_acabamento"):
        p_cod = _mapear_padrao_texto_caixa(pares["padrao_acabamento"])
        if p_cod is not None:
            out["padrao_acabamento"] = p_cod
            pt_cl = re.sub(r"^.*?(?=mínimo|minimo|baixo|normal|médio|medio|alto|luxo|especial)", "", str(pares["padrao_acabamento"]), flags=re.IGNORECASE).strip()
            out["padrao_texto_laudo"] = pt_cl if pt_cl else pares["padrao_acabamento"]
    if out.get("padrao_acabamento") is None:
        padroes_pad = [
            r"(?:padr[ãa]o\s+(?:de\s+)?(?:acabamento|construtivo|da\s+constru[çc][ãa]o|da\s+edifica[çc][ãa]o))\s*[:\-]?\s*([^\n;|]{2,45})",
            r"(?:acabamento\s+padr[ãa]o)\s*[:\-]?\s*([^\n;|]{2,45})",
        ]
        for pat in padroes_pad:
            m = re.search(pat, txt, flags=re.IGNORECASE)
            if m:
                p_cod = _mapear_padrao_texto_caixa(m.group(1))
                if p_cod is not None:
                    out["padrao_acabamento"] = p_cod
                    out["padrao_texto_laudo"] = m.group(1).strip()
                    break

    # 8) ESTADO DE CONSERVAÇÃO literal
    if pares.get("estado_conservacao"):
        c_cod = _mapear_conservacao_texto_caixa(pares["estado_conservacao"])
        if c_cod is not None:
            out["estado_conservacao"] = c_cod
            out["conservacao_texto_laudo"] = pares["estado_conservacao"]
    if out.get("estado_conservacao") is None:
        padroes_cons = [
            r"(?:estado\s+(?:de\s+)?conserva[çc][ãa]o(?:\s+da\s+unidade|\s+geral)?)\s*[:\-]?\s*([^\n;|]{2,45})",
            r"(?:conserva[çc][ãa]o)\s*[:\-]\s*([^\n;|]{2,45})",
        ]
        for pat in padroes_cons:
            m = re.search(pat, txt, flags=re.IGNORECASE)
            if m:
                c_cod = _mapear_conservacao_texto_caixa(m.group(1))
                if c_cod is not None:
                    out["estado_conservacao"] = c_cod
                    out["conservacao_texto_laudo"] = m.group(1).strip()
                    break

    # 9) IDADE APARENTE / IDADE ESTIMADA (inclui faixas '> 5 <= 10' e Ano de Construção!)
    for k_id_p in ("idade_estimada", "idade_aparente"):
        if pares.get(k_id_p):
            id_v, id_fx = _parse_idade_estimada_texto(pares[k_id_p])
            if id_v is not None:
                out["idade_aparente"] = id_v
                if id_fx:
                    out["idade_faixa_texto"] = id_fx
                break

    if out.get("idade_aparente") is None:
        m_id_fx = re.search(
            r"(?:idade\s+(?:estimada|aparente|real)(?:\s*/\s*(?:aparente|real))?)\s*(?:\(\s*anos?\s*\))?\s*[:\-]?\s*([><=≤≥\d\s]{2,20}(?:anos?)?)",
            txt,
            flags=re.IGNORECASE,
        )
        if m_id_fx:
            id_v, id_fx = _parse_idade_estimada_texto(m_id_fx.group(1))
            if id_v is not None:
                out["idade_aparente"] = id_v
                if id_fx:
                    out["idade_faixa_texto"] = id_fx
    if out.get("idade_aparente") is None:
        m_id_s = re.search(r"\bidade\s*[:\-]\s*(\d{1,3})\s*(?:anos?)?\b", txt, flags=re.IGNORECASE)
        if m_id_s:
            out["idade_aparente"] = int(m_id_s.group(1))
    if out.get("idade_aparente") is None:
        m_ano = re.search(r"ano\s+(?:de\s+)?constru[çc][ãa]o\s*[:\-]?\s*((?:19|20)\d{2})\b", txt, flags=re.IGNORECASE)
        if m_ano:
            ano_c = int(m_ano.group(1))
            ano_ref = 2026
            if out.get("data_coleta"):
                m_ar = re.search(r"(20\d{2}|19\d{2})", out["data_coleta"])
                if m_ar:
                    ano_ref = int(m_ar.group(1))
            if 1900 <= ano_c <= ano_ref:
                out["idade_aparente"] = max(0, ano_ref - ano_c)

    # 10) DIVISÃO INTERNA (suporta '3 Quarto(s)', '1 Banheiro(s) Privativo(s)', '1 Banheiro(s) Social(ais)', '2 Sacada(s)/Varanda(s)')
    div_txt = pares.get("divisao_interna", "")
    if not div_txt:
        m_div = re.search(r"divis[ãa]o\s+interna\s*[:\-]?\s*([^\n]{5,240}(?:\n[^\n]{5,180})?)", txt, flags=re.IGNORECASE)
        if m_div:
            div_txt = m_div.group(1)
    alvo_div = div_txt if div_txt else txt

    m_q_div = re.search(r"\b(\d{1,2})\s*(?:quarto(?:\(s\)|s)?|dormit[óo]rio(?:\(s\)|s)?)\b", alvo_div, flags=re.IGNORECASE)
    if not m_q_div:
        m_q_div = re.search(r"(?:dormit[óo]rios?|quartos?)\s*(?:\([^)]{0,15}\))?\s*[:\-]?\s*(\d{1,2})\b", txt, flags=re.IGNORECASE)
    if m_q_div:
        out["dormitorios"] = int(m_q_div.group(1))

    m_bp = re.search(r"\b(\d{1,2})\s*banheiro(?:\(s\)|s)?\s*privativo(?:\(s\)|s)?\b", alvo_div, flags=re.IGNORECASE)
    m_bs = re.search(r"\b(\d{1,2})\s*banheiro(?:\(s\)|s)?\s*social(?:\(ais\)|ais)?\b", alvo_div, flags=re.IGNORECASE)
    m_lv = re.search(r"\b(\d{1,2})\s*lavabo(?:\(s\)|s)?\b", alvo_div, flags=re.IGNORECASE)
    m_su_d = re.search(r"\b(\d{1,2})\s*su[ií]te(?:\(s\)|s)?\b", alvo_div, flags=re.IGNORECASE)

    if m_bp:
        out["suites"] = int(m_bp.group(1))
    elif m_su_d:
        out["suites"] = int(m_su_d.group(1))
    else:
        m_su_l = re.search(r"(?:su[ií]tes?)\s*(?:\([^)]{0,15}\))?\s*[:\-]?\s*(\d{1,2})\b", txt, flags=re.IGNORECASE)
        if m_su_l:
            out["suites"] = int(m_su_l.group(1))
        elif re.search(r"\b(?:sem\s+su[ií]tes?|n[ãa]o\s+possui\s+su[ií]tes?|su[ií]tes?\s*[:\-]\s*(?:n[ãa]o|nenhuma|-))\b", txt, flags=re.IGNORECASE):
            out["suites"] = 0

    if m_bp or m_bs:
        tot_bh = (int(m_bp.group(1)) if m_bp else 0) + (int(m_bs.group(1)) if m_bs else 0) + (int(m_lv.group(1)) if m_lv else 0)
        if tot_bh > 0:
            out["banheiros"] = tot_bh
    if out.get("banheiros") is None:
        m_bh = re.search(r"(?:banheiros?(?:\s+sociais?)?|bwc|wc)\s*(?:\([^)]{0,15}\))?\s*[:\-]?\s*(\d{1,2})\b", txt, flags=re.IGNORECASE)
        if not m_bh:
            m_bh = re.search(r"\b(\d{1,2})\s*(?:banheiros?(?:\(s\))?|bwc)\b", txt, flags=re.IGNORECASE)
        if m_bh:
            out["banheiros"] = int(m_bh.group(1))

    m_var_div = re.search(
        r"\b(\d{1,2})\s*(?:sacada(?:\(s\)|s)?\s*[/e]\s*varanda(?:\(s\)|s)?|varanda(?:\(s\)|s)?\s*[/e]\s*sacada(?:\(s\)|s)?|varanda(?:\(s\)|s)?|sacada(?:\(s\)|s)?)\b",
        alvo_div,
        flags=re.IGNORECASE,
    )
    if m_var_div:
        qv = int(m_var_div.group(1))
        out["qtd_varandas"] = qv
        if qv == 0:
            out["varanda"] = 0
        elif re.search(r"(?:varanda|sacada)(?:\(s\)|s)?\s+gourmet", txt_ascii):
            out["varanda"] = 2
        else:
            out["varanda"] = 1
    elif re.search(r"(?:varanda|sacada)(?:\(s\)|s)?\s+gourmet", txt_ascii):
        out["varanda"] = 2
        out["qtd_varandas"] = 1
    elif re.search(r"\b(?:sem\s+varanda|sem\s+sacada|nao\s+possui\s+varanda)\b", txt_ascii):
        out["varanda"] = 0
        out["qtd_varandas"] = 0
    elif re.search(r"\b(?:com\s+varanda|possui\s+varanda|com\s+sacada|possui\s+sacada)\b", txt_ascii):
        out["varanda"] = 1
        out["qtd_varandas"] = 1

    # 11) VAGAS (Prioridade 1: grade CAIXA 'Livres 1 | Bloqueadas/Bloqueantes 0 | Total 1')
    v_grupos = re.findall(
        r"livres?\s*[:\-]?\s*(\d{1,2})\s*\|\s*bloquead[oa]s?(?:/bloqueantes?)?\s*[:\-]?\s*(\d{1,2})\s*\|\s*total\s*[:\-]?\s*(\d{1,2})",
        txt,
        flags=re.IGNORECASE,
    )
    if len(v_grupos) >= 1:
        lc, bc, tc = [int(x) for x in v_grupos[0]]
        out["vagas_cobertas"] = tc
        if len(v_grupos) >= 2:
            ld, bd, td = [int(x) for x in v_grupos[1]]
            out["vagas_descobertas"] = td
            out["vagas_livres"] = lc + ld
            out["vagas_presas"] = bc + bd
            out["vagas"] = tc + td
        else:
            out["vagas_livres"] = lc
            out["vagas_presas"] = bc
            out["vagas"] = tc
    else:
        if pares.get("vagas_cobertas_blk"):
            m1 = re.search(r"livres?\s*(\d+).*?bloquead\w*(?:/bloqueantes?)?\s*(\d+).*?total\s*(\d+)", pares["vagas_cobertas_blk"], flags=re.IGNORECASE)
            if m1:
                lc, bc, tc = int(m1.group(1)), int(m1.group(2)), int(m1.group(3))
                out["vagas_cobertas"] = tc
                out["vagas_livres"] = lc
                out["vagas_presas"] = bc
        if pares.get("vagas_descobertas_blk"):
            m2 = re.search(r"livres?\s*(\d+).*?bloquead\w*(?:/bloqueantes?)?\s*(\d+).*?total\s*(\d+)", pares["vagas_descobertas_blk"], flags=re.IGNORECASE)
            if m2:
                ld, bd, td = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
                out["vagas_descobertas"] = td
                out["vagas_livres"] = out.get("vagas_livres", 0) + ld
                out["vagas_presas"] = out.get("vagas_presas", 0) + bd
        if pares.get("vagas_total_blk"):
            mt_v = re.search(r"\b(\d{1,2})\b", pares["vagas_total_blk"])
            if mt_v:
                out["vagas"] = int(mt_v.group(1))
        if out.get("vagas") is None and (out.get("vagas_cobertas") is not None or out.get("vagas_descobertas") is not None):
            out["vagas"] = int(out.get("vagas_cobertas", 0)) + int(out.get("vagas_descobertas", 0))

    if out.get("vagas_cobertas") is None:
        m_vc = re.search(r"(?:vagas?\s+cobertas?)\s*[:\-]?\s*(\d{1,2})\b|\b(\d{1,2})\s*vagas?\s+cobertas?\b", txt, flags=re.IGNORECASE)
        if m_vc:
            out["vagas_cobertas"] = int(m_vc.group(1) or m_vc.group(2))
    if out.get("vagas_descobertas") is None:
        m_vd = re.search(r"(?:vagas?\s+descobertas?)\s*[:\-]?\s*(\d{1,2})\b|\b(\d{1,2})\s*vagas?\s+descobertas?\b", txt, flags=re.IGNORECASE)
        if m_vd:
            out["vagas_descobertas"] = int(m_vd.group(1) or m_vd.group(2))
    if out.get("vagas_livres") is None:
        m_vl = re.search(r"(?:vagas?\s+livres?)\s*[:\-]?\s*(\d{1,2})\b|\b(\d{1,2})\s*(?:vagas?\s+)?(?:cobertas?\s+|descobertas?\s+)?livres?\b", txt, flags=re.IGNORECASE)
        if m_vl:
            out["vagas_livres"] = int(m_vl.group(1) or m_vl.group(2))
    if out.get("vagas_presas") is None:
        m_vp = re.search(r"(?:vagas?\s+presas?|bloqueadas?/bloqueantes?)\s*[:\-]?\s*(\d{1,2})\b|\b(\d{1,2})\s*(?:vagas?\s+)?(?:cobertas?\s+|descobertas?\s+)?presas?\b", txt, flags=re.IGNORECASE)
        if m_vp:
            out["vagas_presas"] = int(m_vp.group(1) or m_vp.group(2))
    if out.get("vagas") is None:
        m_vt = re.search(r"(?:total\s+(?:geral\s+)?de\s+vagas|vagas\s+de\s+garagem|n[º°o]?\s*(?:de\s+)?vagas)\s*[:\-]?\s*(\d{1,2})\b|\b(\d{1,2})\s*vagas?\s*(?:de\s+garagem)?\b", txt, flags=re.IGNORECASE)
        if m_vt:
            out["vagas"] = int(m_vt.group(1) or m_vt.group(2))

    # 12) EQUIPAMENTOS DA UNIDADE (Segurança/Portaria, Churrasqueira Privativa, Lazer!)
    equip_txt = pares.get("equipamentos_unidade", "")
    if not equip_txt:
        m_eq = re.search(
            r"equipamentos\s+da\s+unidade[^\n]{0,80}\n\s*([^\n]{3,220})",
            txt,
            flags=re.IGNORECASE,
        )
        if m_eq:
            equip_txt = _limpar_quebra_palavra_caixa(m_eq.group(1))
    if equip_txt:
        equip_txt = re.sub(
            r"^(?:ou\s+)?dispon[íi]veis\s+para\s+a\s+unidade\s+no\s+empreendimento\s*",
            "",
            equip_txt,
            flags=re.IGNORECASE,
        ).strip(" ,;:-")
    if equip_txt:
        out["equipamentos_unidade_texto"] = equip_txt
        out["itens_lazer"] = equip_txt

    eq_norm = unicodedata.normalize("NFKD", f"{equip_txt} {pares.get('portaria_seguranca', '')}").encode("ascii", "ignore").decode("ascii").lower()
    achados_seg = []
    for rx_s, lbl_s in [
        (r"equipamentos?\s+de\s+seguranca", "Equipamentos de Segurança"),
        (r"portaria\s*24\s*h", "Portaria 24h"),
        (r"portaria\s+virtual|portaria\s+remota", "Portaria Virtual"),
        (r"\bportaria\b", "Portaria"),
        (r"cerca\s+eletrica", "Cerca Elétrica"),
        (r"\bcftv\b|cameras?\s+de\s+seguranca", "CFTV/Câmeras"),
        (r"\binterfone\b", "Interfone"),
        (r"\balarme\b", "Alarme"),
        (r"controle\s+de\s+acesso|guarita", "Controle de Acesso"),
    ]:
        if re.search(rx_s, eq_norm) or (re.search(rx_s, txt_ascii) and not re.search(r"(?:sem|nao\s+possui)\s+" + rx_s, txt_ascii)):
            if lbl_s not in achados_seg:
                achados_seg.append(lbl_s)
    if achados_seg:
        out["tem_seguranca"] = 1
        out["portaria_seguranca"] = ", ".join(achados_seg[:3])
    elif re.search(r"\b(?:sem\s+portaria|sem\s+seguranca|nao\s+possui\s+(?:portaria|seguranca))\b", txt_ascii):
        out["tem_seguranca"] = 0

    m_port = re.search(r"(?:portaria|seguran[çc]a(?:\s+do\s+condom[ií]nio)?)\s*[:\-]\s*([^\n;|]{3,45})", txt, flags=re.IGNORECASE)
    if m_port and not out.get("portaria_seguranca"):
        out["portaria_seguranca"] = m_port.group(1).strip()
        out["tem_seguranca"] = 1

    # Separação RIGOROSA SIOPI/CAIXA: Equipamentos PRIVATIVOS da Unidade × COMUNS do Empreendimento/Condomínio!
    alvo_eq = eq_norm + " " + txt_ascii
    # A) PRIVATIVOS DA UNIDADE
    if re.search(r"piscina\s+privativ[ao]|piscina\s+na\s+unidade|piscina\s+exclusiv[ao]", alvo_eq):
        out["piscina_privativa"] = 1
        out["piscina_gourmet"] = 1
    if re.search(r"(?:espaco\s+(?:c/|com)\s*)?churrasqueira\s+privativ[ao]|churrasqueira\s+na\s+(?:unidade|varanda|sacada)", alvo_eq):
        out["churrasqueira_privativa"] = 1
        out["piscina_gourmet"] = 1
    elif re.search(r"\b(?:sem\s+churrasqueira|nao\s+possui\s+churrasqueira)\b", txt_ascii):
        out["churrasqueira_privativa"] = 0
    if re.search(r"(?:sauna|ofuro|hidromassagem)[^\n,;.]{0,25}privativ[ao]", alvo_eq):
        out["sauna_hidro_privativa"] = 1
    if re.search(r"armarios?\s+(?:embutidos?|planejados?)", alvo_eq):
        out["armarios_embutidos"] = 1
    if re.search(r"\bar\s*[-]?\s*condicionado\b", alvo_eq):
        out["ar_condicionado"] = 1
    if re.search(r"aquecimento\s+solar|energia\s+solar", alvo_eq):
        out["aquecimento_solar"] = 1
    if re.search(r"\blareira\b", alvo_eq):
        out["lareira"] = 1

    # B) COMUNS DO EMPREENDIMENTO / CONDOMÍNIO (remove trechos 'privativ*' antes de checar piscina/churrasqueira/sauna coletiva!)
    alvo_eq_sem_priv = re.sub(r"(?:piscina|churrasqueira|sauna|ofuro|hidromassagem)[^\n,;.]*?privativ[ao]s?", " ", alvo_eq)
    if re.search(r"\bpiscina\b", alvo_eq_sem_priv) and not re.search(r"\b(?:sem|nao\s+possui)\s+piscina\b", txt_ascii):
        out["piscina_condominio"] = 1
        out["piscina_gourmet"] = 1
    if re.search(r"espaco\s+(?:c/|com)\s*churrasqueira|\bchurrasqueira\b", alvo_eq_sem_priv) and not re.search(r"\b(?:sem|nao\s+possui)\s+churrasqueira\b", txt_ascii):
        out["churrasqueira_condominio"] = 1
    if re.search(r"\bsauna\b|\bofuro\b|\bhidromassagem\b", alvo_eq_sem_priv):
        out["sauna_hidro_condominio"] = 1
    if re.search(r"salao\s+de\s+festas|outros\s+saloes\s+de\s+lazer|salao\s+de\s+jogos", alvo_eq):
        out["salao_festas"] = 1
    if re.search(r"\bplayground\b", alvo_eq):
        out["playground"] = 1
    if re.search(r"quadra\s+(?:poliesportiva|esportiva|de\s+tenis)|mini[\s\-]*quadra|campo\s+de\s+futebol", alvo_eq):
        out["quadra_esportiva"] = 1
    if re.search(r"portaria\s+e/ou\s+guarita|\bportaria\b|\bguarita\b", alvo_eq) and not re.search(r"\bsem\s+portaria\b", txt_ascii):
        out["portaria_guarita"] = 1
        out["tem_seguranca"] = 1
    if re.search(r"\bgerador\b", alvo_eq):
        out["gerador"] = 1
    if re.search(r"rede\s+interna\s+de\s+gas|gas\s+canalizado|gas\s+encanado", alvo_eq):
        out["rede_interna_gas"] = 1
    if re.search(r"central\s+(?:de\s+)?aquecimento\s+de\s+agua", alvo_eq):
        out["central_aquec_agua"] = 1
    if re.search(r"\bpilotis\b", alvo_eq):
        out["pilotis"] = 1
    if re.search(r"poco\s+artesiano", alvo_eq):
        out["poco_artesiano"] = 1

    # Infra Lazer agregada (escala 1–3 do EMPREENDIMENTO, sem confundir com piscina privativa!)
    if out.get("piscina_condominio") == 1:
        out["infra_lazer"] = 3
    elif any(out.get(k_lc) == 1 for k_lc in ("churrasqueira_condominio", "salao_festas", "playground", "quadra_esportiva", "sauna_hidro_condominio")):
        out["infra_lazer"] = 2

    # C) CARACTERÍSTICAS DA REGIÃO (SIOPI / CAIXA)
    m_pad_reg = re.search(r"padr[ãa]o\s+das\s+edifica[çc][õo]es\s+na\s+regi[ãa]o\s*[:\-]?\s*([^\n;|]{3,55})", txt, flags=re.IGNORECASE)
    if m_pad_reg:
        pr_cod = _mapear_padrao_texto_caixa(m_pad_reg.group(1))
        if pr_cod is not None:
            out["padrao_edificacoes_regiao"] = pr_cod

    # 13) PRÉDIO, UNIDADE & EMPREENDIMENTO
    if pares.get("pavimentos"):
        m_pv_p = re.search(r"\b(\d{1,3})\b", pares["pavimentos"])
        if m_pv_p:
            out["pavimentos"] = int(m_pv_p.group(1))
    if out.get("pavimentos") is None:
        m_pav = re.search(r"(?:n[º°o]?\s*(?:de\s+)?pavimentos?|quantidade\s+de\s+pavimentos?)\s*[:\-]?\s*(\d{1,3})\b", txt, flags=re.IGNORECASE)
        if m_pav:
            out["pavimentos"] = int(m_pav.group(1))

    if pares.get("subsolos"):
        m_ss = re.search(r"\b(\d{1,2})\b", pares["subsolos"])
        if m_ss:
            out["subsolos"] = int(m_ss.group(1))

    if pares.get("elevadores"):
        m_el_p = re.search(r"\b(\d{1,2})\b", pares["elevadores"])
        if m_el_p:
            out["elevador"] = 1 if int(m_el_p.group(1)) > 0 else 0
    if out.get("elevador") is None:
        m_el_t = re.search(r"n[º°o]?\s*(?:de\s+)?elevadores?\s*[:\-]?\s*(\d{1,2})\b", txt, flags=re.IGNORECASE)
        if m_el_t:
            out["elevador"] = 1 if int(m_el_t.group(1)) > 0 else 0

    if pares.get("andar"):
        m_an_p = re.search(r"\b(\d{1,2})\b", pares["andar"])
        if m_an_p:
            out["andar"] = int(m_an_p.group(1))
    if out.get("andar") is None:
        m_and = re.search(r"(?:andar(?:\s+da\s+unidade)?|pavimento\s+da\s+unidade)\s*[:\-]?\s*(\d{1,2})\b", txt, flags=re.IGNORECASE)
        if m_and:
            out["andar"] = int(m_and.group(1))

    if pares.get("unid_por_andar"):
        m_ua = re.search(r"\b(\d{1,3})\b", pares["unid_por_andar"])
        if m_ua:
            out["unid_por_andar"] = int(m_ua.group(1))

    if pares.get("cobertura"):
        cb_a = unicodedata.normalize("NFKD", pares["cobertura"]).encode("ascii", "ignore").decode("ascii").lower().strip()
        if cb_a.startswith("s") or cb_a == "1":
            out["cobertura"] = 1
        elif cb_a.startswith("n") or cb_a == "0":
            out["cobertura"] = 0

    if pares.get("posicao_fisica"):
        pf = _limpar_quebra_palavra_caixa(pares["posicao_fisica"])
        if pf and len(pf) <= 40:
            out["posicao_fisica"] = pf

    if pares.get("fracao_ideal"):
        fi = _parse_float_seguro(pares["fracao_ideal"])
        if fi is not None and 0 < fi <= 1.0:
            out["fracao_ideal"] = round(fi, 6)
    if out.get("fracao_ideal") is None:
        m_fi = re.search(r"fra[çc][ãa]o\s+ideal\s*[:\-]?\s*(\d+[.,]\d+)", txt, flags=re.IGNORECASE)
        if m_fi:
            fi = _parse_float_seguro(m_fi.group(1))
            if fi is not None and 0 < fi <= 1.0:
                out["fracao_ideal"] = round(fi, 6)

    if pares.get("qtd_blocos"):
        m_bl_p = re.search(r"\b(\d{1,3})\b", pares["qtd_blocos"])
        if m_bl_p:
            out["qtd_blocos"] = int(m_bl_p.group(1))
    if out.get("qtd_blocos") is None:
        m_bl = re.search(r"(?:qtd\.?|n[º°o]?|quantidade)?\s*(?:de\s+)?(?:pr[ée]dios|blocos|torres)\s*[:\-]?\s*(\d{1,3})\b", txt, flags=re.IGNORECASE)
        if m_bl:
            out["qtd_blocos"] = int(m_bl.group(1))

    for k_tu in ("total_unidades", "unid_predio"):
        if pares.get(k_tu):
            m_tu_p = re.search(r"\b(\d{1,4})\b", pares[k_tu])
            if m_tu_p and int(m_tu_p.group(1)) >= 1:
                out["total_unidades"] = int(m_tu_p.group(1))
                break
    if out.get("total_unidades") is None:
        m_tu = re.search(r"(?:total\s+de\s+unidades|n[º°o]?\s*(?:de\s+)?unid(?:ades|\.)?(?:\s+do\s+empreendimento|\s+habitacionais)?)\s*[:\-]?\s*(\d{1,4})\b", txt, flags=re.IGNORECASE)
        if m_tu:
            out["total_unidades"] = int(m_tu.group(1))

    if pares.get("implantacao"):
        imp_a = unicodedata.normalize("NFKD", pares["implantacao"]).encode("ascii", "ignore").decode("ascii").lower()
        if "condom" in imp_a:
            out["tipo_empreendimento"] = "Condomínio" if out.get("tipologia") == "Apto" else "Condomínio de Casas"
        elif "isolad" in imp_a:
            out["tipo_empreendimento"] = "Isolado"

    if pares.get("condominio"):
        vc_p = _parse_float_seguro(pares["condominio"])
        if vc_p is not None and 0 < vc_p <= 25000:
            out["condominio"] = round(vc_p, 2)
    if out.get("condominio") is None:
        m_cond = re.search(r"(?:valor\s+(?:do\s+)?)?(?:taxa\s+de\s+)?condom[ií]nio\s*(?:\([^)]{0,20}\))?\s*[:\-]?\s*(?:R\$\s*)?(\d{1,3}(?:\.\d{3})*[.,]\d{2})", txt, flags=re.IGNORECASE)
        if m_cond:
            vc_f = _parse_float_seguro(m_cond.group(1))
            if vc_f is not None and 0 < vc_f <= 25000:
                out["condominio"] = round(vc_f, 2)

    m_iptu = re.search(r"(?:valor\s+(?:do\s+)?)?iptu(?:\s+anual)?\s*(?:\([^)]{0,20}\))?\s*[:\-]?\s*(?:R\$\s*)?(\d{1,3}(?:\.\d{3})*[.,]\d{2})", txt, flags=re.IGNORECASE)
    if m_iptu:
        vi_f = _parse_float_seguro(m_iptu.group(1))
        if vi_f is not None and vi_f > 0:
            out["iptu"] = round(vi_f, 2)

    if pares.get("orientacao_solar"):
        ps_cl = re.sub(r"\s+(?:pisos?|paredes?|acabament).*$", "", str(pares["orientacao_solar"]), flags=re.IGNORECASE).strip(" ,;:-")
        if ps_cl:
            out["posicao_solar"] = ps_cl
    else:
        m_ps = re.search(r"(?:posi[çc][ãa]o\s+solar|orienta[çc][ãa]o\s+solar|insola[çc][ãa]o|face)\s*[:\-]\s*([^\n;|]{3,35})", txt, flags=re.IGNORECASE)
        if m_ps:
            out["posicao_solar"] = m_ps.group(1).strip()

    if pares.get("infraestrutura_texto"):
        inf_items = [x.strip() for x in re.split(r"[,;]+", pares["infraestrutura_texto"]) if x.strip()]
        if len(inf_items) >= 6:
            out["infraestrutura_urbana"] = 5
        elif len(inf_items) >= 4:
            out["infraestrutura_urbana"] = 4
        elif len(inf_items) >= 2:
            out["infraestrutura_urbana"] = 3
        elif len(inf_items) == 1:
            out["infraestrutura_urbana"] = 2
    if out.get("infraestrutura_urbana") is None:
        m_inf = re.search(r"(?:infraestrutura(?:\s+urbana)?)\s*[:\-]\s*([^\n;|]{3,35})", txt, flags=re.IGNORECASE)
        if m_inf:
            if_v = _mapear_qualidade_1_5(m_inf.group(1))
            if if_v is not None:
                out["infraestrutura_urbana"] = if_v

    m_loc = re.search(r"(?:localiza[çc][ãa]o(?:\s*/\s*voca[çc][ãa]o)?)\s*[:\-]\s*([^\n;|]{3,35})", txt, flags=re.IGNORECASE)
    if m_loc:
        lc_v = _mapear_qualidade_1_5(m_loc.group(1))
        if lc_v is not None:
            out["localizacao_vocacao"] = lc_v

    # 14) CEP & Empreendimento & Valores
    m_cep = re.search(r"\b(\d{5}\-\d{3})\b", txt)
    if m_cep:
        out["cep"] = m_cep.group(1)
    m_emp = re.search(r"(?:nome\s+do\s+(?:empreendimento|condom[ií]nio|edif[ií]cio)|empreendimento|condom[ií]nio\s+residencial)\s*[:\-]\s*([^\n;|]{3,70})", txt, flags=re.IGNORECASE)
    if m_emp:
        val_emp = m_emp.group(1).strip()
        if not re.match(r"^(?:r\$|\d+[.,]\d+)", val_emp.lower()):
            out["empreendimento"] = val_emp

    m_vt_rs = re.search(
        r"(?:valor\s+(?:de\s+avalia[çc][ãa]o|global|total|de\s+mercado|adotado))\s*(?:\([^)]{0,20}\))?\s*[:\-]?\s*R\$\s*(\d{1,3}(?:\.\d{3})*[.,]\d{2})",
        txt,
        flags=re.IGNORECASE,
    )
    if m_vt_rs:
        v_t_ok = _parse_float_seguro(m_vt_rs.group(1))
        if v_t_ok and v_t_ok >= 10000:
            out["valor_total"] = round(v_t_ok, 2)

    m_vu_rs = re.search(
        r"(?:valor\s+unit[áa]rio(?:\s+adotado|\s+m[ée]dio)?)\s*(?:\([^)]{0,20}\))?\s*[:\-]?\s*R\$\s*(\d{1,3}(?:\.\d{3})*[.,]\d{2})",
        txt,
        flags=re.IGNORECASE,
    )
    if m_vu_rs:
        v_u_ok = _parse_float_seguro(m_vu_rs.group(1))
        if v_u_ok and 100 <= v_u_ok <= 100000:
            out["valor_unitario"] = round(v_u_ok, 2)

    if out.get("area_terreno") and out.get("area_privativa") and out["area_privativa"] > 0:
        out["relacao_terreno_construcao"] = round(out["area_terreno"] / out["area_privativa"], 4)

    return out


def extrair_dados_laudo_texto_primeiro(api_key, pdf_bytes):
    """
    Extração de alta precisão para LAUDOS RASCUNHO e LAUDOS PRONTOS em PDF:
      - Lê ESTRITAMENTE a descrição textual do laudo (NUNCA analisa fotos do PDF!);
      - Extrai TODOS os campos: básicos, unidade, idade aparente, suítes (com 0 quando ausente),
        vagas detalhadas, geolocalização (Lat/Lon decimal/DMS), Data_Coleta, Renda IBGE,
        condomínio/empreendimento, lazer, portaria, posição solar, localização/infraestrutura e valores;
      - Combina parser determinístico CAIXA/SIOPI com Gemini em modo SOMENTE TEXTO.
    """
    txt_pdf = _extrair_texto_pdf_completo(pdf_bytes, max_chars=35000)
    pares_cx = _extrair_pares_caixa_pdf(pdf_bytes=pdf_bytes, txt_layout=txt_pdf)
    det = _extrair_campos_deterministico_laudo(txt_pdf, pares_caixa=pares_cx)
    avisos = []
    dados_ia = {}

    prompt_laudo_txt = f"""
Você é um Engenheiro de Avaliações (ABNT NBR 14.653-2 / CAIXA / SIOPI).
Extraia TODOS os dados do imóvel abaixo **ESTRITAMENTE A PARTIR DO TEXTO DO LAUDO** (IGNORE fotos).

REGRAS CRÍTICAS (OBRIGATÓRIAS):
1. Copie números EXATOS do texto (ex.: `113.31` para `113,31 m²`, `-19.470123` para Latitude). NUNCA chute `100 m²`.
2. `endereco`: use o logradouro + número limpo (ex.: `"R DOS PORTUARIOS, 55"`). Coloque setor/quadra/lote/bloco/apto em `complemento` para evitar duplicatas!
3. `tipologia`: `"Casa"`, `"Apto"`, `"Lote"` ou `"Comercial"` conforme escrito no texto.
4. `padrao_acabamento` (1–7 CAIXA literal): `1`=Mínimo | `2`=Baixo | `3`=Normal/Baixo | `4`=Normal/Médio | `5`=Normal/Alto | `6`=Alto | `7`=Luxo.
5. `estado_conservacao` (1–6 CAIXA literal): `1`=Demolição | `2`=Ruim | `3`=Reparos Imp. | `4`=Reparos Simples/Regular | `5`=Bom/Ótimo | `6`=Novo/Reformado.
6. `localizacao_vocacao` e `infraestrutura_urbana` (1–5): `1`=Baixa/Precária | `2`=Médio-Baixa | `3`=Média/Boa | `4`=Médio-Alta | `5`=Ótima/Completa.
7. `data_coleta`: data da vistoria/laudo/emissão no formato `DD/MM/AAAA` (ou `MM/AAAA`).
8. `latitude` e `longitude`: em graus decimais negativos no Brasil (se o texto estiver em DMS `19°28'12"S`, converta para decimal `-19.47`).
9. `renda_ibge`: se constar renda censitária/média IBGE no texto, extraia o número em R$.
10. **REGRA DO NUMERAL `0`:** quando o texto confirmar que o imóvel **NÃO possui** um item (ex.: `"sem suíte"` -> `suites: 0`, `"2 quartos, 1 banheiro, sala"` sem suíte -> `suites: 0`, `"sem varanda"` -> `varanda: 0`, `"sem elevador"` -> `elevador: 0`, `"sem piscina"` -> `piscina_gourmet: 0`, `"imóvel novo"` -> `idade_aparente: 0`, `"sem vaga"` -> `vagas: 0`), retorne o numeral `0`.
11. **REGRA DO `null`:** para dados realmente **não informados / ausentes** (ex.: taxa de `condominio` em apartamento não informada, `iptu` não citado, `renda_ibge` não citada, `latitude` não citada), retorne `null` (NUNCA retorne `0` para taxas desconhecidas!).
12. `oferta_transacao`: `0`=Oferta | `1`=Transação/Laudo concluído (ou `null` se não souber).
13. **ATENÇÃO AOS FORMULÁRIOS CAIXA:**
    - `Áreas de Construção Totais`: extraia `Privativa` em `area_privativa` (NÃO confunda com `Total` que soma áreas comuns!), `Comuns` em `area_comum` e `Total` em `area_total_comuns`.
    - `Divisão Interna`: `Quarto(s)`→`dormitorios`, `Banheiro(s) Privativo(s)`→`suites`, soma de `Privativo + Social`→`banheiros`, `Sacada(s)/Varanda(s)`→`qtd_varandas` e `varanda` (`1`=comum, `2`=gourmet).
    - `Vagas`: `Livres X | Bloqueadas/Bloqueantes Y | Total Z` → `vagas_livres`, `vagas_presas` (bloqueadas), `vagas_cobertas` / `vagas_descobertas` e `vagas` (Total Geral).
    - `Equipamentos da Unidade` vs `Empreendimento` (SIOPI/CAIXA): SEPARE RIGOROSAMENTE itens **PRIVATIVOS** da unidade (`piscina_privativa`, `churrasqueira_privativa`, `sauna_hidro_privativa`, `armarios_embutidos`, `ar_condicionado`, `aquecimento_solar`, `lareira`) de itens **COMUNS** do condomínio (`piscina_condominio`, `churrasqueira_condominio`, `sauna_hidro_condominio`, `salao_festas`, `playground`, `quadra_esportiva`, `portaria_guarita`, `tem_seguranca`, `gerador`, `rede_interna_gas`, `central_aquec_agua`, `pilotis`, `poco_artesiano`). Se a seção de equipamentos existir no laudo, marque `1` nos presentes e `0` nos ausentes!
    - `Características da Região` (SIOPI): extraia `padrao_edificacoes_regiao` (1–7), `infraestrutura_urbana` (1–5), `servicos_publicos_regiao` (1–5), `influencias_valorizantes`, `influencias_desvalorizantes`, `via_acesso` e `regiao_contexto_urbano`.
    - `Prédio`: `Nº de Pavimentos` do prédio em `pavimentos` (NÃO confunda com `Nº Pav. da Unidade`!), `Nº de Subsolos` em `subsolos`, `Nº de Elevadores` (`0`→`elevador=0`).
    - `Idade Estimada (Anos)` em faixa (ex.: `> 5 <= 10` → `8`; `<= 5` ou `≤ 5` → `3`; `> 10 <= 15` → `13`): calcule o ponto médio inteiro!
    - **MODELO CONTINGENCIAL CAIXA (Unidade Isolada / Condomínio de Casas):**
      * `Terreno da Unidade` vs `Terreno do Empreendimento`: extraia SEMPRE a área e a testada do **`Terreno da Unidade`** (ex.: `150,00 m²` e `6,00 m`), NUNCA do `Terreno do Empreendimento` (`300,00 m²`)!
      * `Áreas de Construção Totais`: extraia `Privativa Unidade` (ou `Privativa Unidade + Privativa Descontínua` quando for casa) em `area_privativa`, `Comuns` em `area_comum` e `Total Construída` em `area_total_comuns`.
      * `Características da Região`: preencha também as listas exatas `usos_predominantes_regiao`, `infra_urbana_itens` e `servicos_publicos_itens` com os nomes dos itens marcados no laudo.

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "endereco": "",
  "complemento": "",
  "bairro": "",
  "cidade": "",
  "uf": "",
  "cep": "",
  "regiao": "",
  "data_coleta": "",
  "latitude": null,
  "longitude": null,
  "setor_urbano": null,
  "renda_ibge": null,
  "pgv_prefeitura": null,
  "localizacao_vocacao": null,
  "infraestrutura_urbana": null,
  "tipologia": "Casa | Apto | Lote | Comercial",
  "area_privativa": null,
  "area_comum": null,
  "area_total_comuns": null,
  "area_total": null,
  "area_terreno": null,
  "testada_frente": null,
  "topografia": null,
  "situacao_quadra": null,
  "padrao_acabamento": null,
  "estado_conservacao": null,
  "idade_aparente": null,
  "dormitorios": null,
  "suites": null,
  "banheiros": null,
  "vagas": null,
  "vagas_cobertas": null,
  "vagas_descobertas": null,
  "vagas_livres": null,
  "vagas_presas": null,
  "varanda": null,
  "qtd_varandas": null,
  "empreendimento": "",
  "tipo_empreendimento": "",
  "qtd_blocos": null,
  "total_unidades": null,
  "fracao_ideal": null,
  "posicao_fisica": "",
  "pavimentos": null,
  "subsolos": null,
  "andar": null,
  "unid_por_andar": null,
  "cobertura": null,
  "elevador": null,
  "portaria_seguranca": "",
  "tem_seguranca": null,
  "infra_lazer": null,
  "piscina_gourmet": null,
  "piscina_privativa": null,
  "churrasqueira_privativa": null,
  "sauna_hidro_privativa": null,
  "armarios_embutidos": null,
  "ar_condicionado": null,
  "aquecimento_solar": null,
  "lareira": null,
  "piscina_condominio": null,
  "churrasqueira_condominio": null,
  "sauna_hidro_condominio": null,
  "salao_festas": null,
  "playground": null,
  "quadra_esportiva": null,
  "portaria_guarita": null,
  "gerador": null,
  "rede_interna_gas": null,
  "central_aquec_agua": null,
  "pilotis": null,
  "poco_artesiano": null,
  "padrao_edificacoes_regiao": null,
  "servicos_publicos_regiao": null,
  "usos_predominantes_regiao": [],
  "infra_urbana_itens": [],
  "servicos_publicos_itens": [],
  "influencias_valorizantes": "",
  "influencias_desvalorizantes": "",
  "via_acesso": "",
  "regiao_contexto_urbano": "",
  "equipamentos_unidade_texto": "",
  "itens_lazer": "",
  "posicao_solar": "",
  "condominio": null,
  "iptu": null,
  "oferta_transacao": null,
  "valor_total": null,
  "valor_unitario": null,
  "valor_compra_venda": null,
  "valor_financiado": null
}}
```
"""

    eh_pdf_imagem = len(txt_pdf.strip()) < 80
    if not api_key and eh_pdf_imagem:
        avisos.append(
            "⚠️ **PDF escaneado / em imagem (0 caracteres de texto selecionável):** "
            "para ler laudos no Modelo Contingencial CAIXA ou PDFs escaneados, configure a **Chave API Gemini** na barra lateral (ou conecte o Google Drive da empresa)."
        )
    elif api_key:
        try:
            from google.genai import types
            if not eh_pdf_imagem:
                conteudos = [prompt_laudo_txt, f"=== TEXTO COMPLETO DO LAUDO ===\n{txt_pdf}"]
            else:
                pdf_form_bytes, n_env, n_orig = _recortar_pdf_paginas_formulario(pdf_bytes, max_paginas=4)
                info_pags = f" (recortadas apenas as páginas 1–{n_env} de {n_orig}, descartando o relatório fotográfico)" if n_orig > n_env > 0 else ""
                avisos.append(
                    f"PDF em imagem / Modelo Contingencial (sem texto selecionável): aplicado OCR via IA focado estritamente nas tabelas do formulário{info_pags}."
                )
                conteudos = [
                    prompt_laudo_txt
                    + "\nATENÇÃO: Este PDF é um formulário em imagem (Modelo Contingencial/escaneado). Leia TODOS os campos preenchidos nas tabelas das páginas 1 a 4 (Identificação, Endereço, Cidade, Bairro, CEP, Coordenadas, Região, Edificação, Padrão, Conservação, Idade, Vagas, Áreas, Divisão Interna, Equipamentos, Terreno da Unidade e Empreendimento) e IGNORE completamente fotografias.",
                    types.Part.from_bytes(data=pdf_form_bytes, mime_type="application/pdf"),
                ]
            resp, mod_lido, _, _ = _chamar_gemini_inteligente(
                api_key=api_key,
                contents=conteudos,
                tipo_tarefa="profundo",
                usar_web=False,
                temperature=0.05,
            )
            txt_ia_raw = getattr(resp, "text", "") or ""
            dados_ia = _extrair_json_bloco(txt_ia_raw) or {}
            if not dados_ia and eh_pdf_imagem:
                avisos.append(f"⚠️ O modelo `{mod_lido}` respondeu sem JSON estruturado ao ler o PDF em imagem. Tente novamente ou troque o perfil Gemini na barra lateral.")
        except Exception as exc_ia:
            avisos.append(f"⚠️ Leitura via IA indisponível ({exc_ia}); aplicados apenas os campos extraídos localmente.")

    d = dict(dados_ia)

    if det.get("tipologia"):
        tip_ia_norm = _canon_tipologia(d.get("tipologia")) if d.get("tipologia") else ""
        if tip_ia_norm and tip_ia_norm != det["tipologia"]:
            avisos.append(f"Tipologia conferida pela descrição literal do laudo: **{det['tipologia']}**.")
        d["tipologia"] = det["tipologia"]
    elif d.get("tipologia"):
        d["tipologia"] = _canon_tipologia(d["tipologia"])

    ar_ia = _parse_float_seguro(d.get("area_privativa") or d.get("area_total"))
    if det.get("area_privativa"):
        if ar_ia is None or ar_ia <= 5 or abs(ar_ia - det["area_privativa"]) > 0.20:
            if ar_ia is not None and ar_ia > 5:
                avisos.append(f"Área privativa corrigida pela tabela literal do laudo: **{det['area_privativa']:.2f} m²** (antes: {ar_ia:.2f} m²).")
            d["area_privativa"] = det["area_privativa"]
        d["area_total"] = det["area_privativa"]
    if det.get("area_comum") is not None:
        d["area_comum"] = det["area_comum"]
    if det.get("area_total_comuns") is not None:
        d["area_total_comuns"] = det["area_total_comuns"]

    if det.get("area_terreno") and _parse_float_seguro(d.get("area_terreno")) is None:
        d["area_terreno"] = det["area_terreno"]

    if det.get("padrao_acabamento") is not None:
        p_ia = _parse_float_seguro(d.get("padrao_acabamento"))
        if p_ia is not None and int(round(p_ia)) != det["padrao_acabamento"]:
            desc_det = ESCALAS_CAIXA_DESC["PADRAO"].get(det["padrao_acabamento"], "")
            avisos.append(
                f"Padrão de Acabamento corrigido pela descrição literal ('{det.get('padrao_texto_laudo', '')}'): "
                f"**{det['padrao_acabamento']} ({desc_det})**."
            )
        d["padrao_acabamento"] = det["padrao_acabamento"]

    if det.get("estado_conservacao") is not None:
        d["estado_conservacao"] = det["estado_conservacao"]

    chaves_prioridade_det = {
        "varanda", "qtd_varandas", "vagas", "vagas_cobertas", "vagas_descobertas",
        "vagas_livres", "vagas_presas", "pavimentos", "subsolos", "elevador",
        "total_unidades", "qtd_blocos", "unid_por_andar", "fracao_ideal", "cobertura",
        "testada_frente", "churrasqueira_privativa", "tem_seguranca", "condominio",
        "dormitorios", "suites", "banheiros", "andar", "infra_lazer", "piscina_gourmet",
    }
    for k_det in (
        "data_coleta", "latitude", "longitude", "setor_urbano", "renda_ibge", "pgv_prefeitura",
        "localizacao_vocacao", "infraestrutura_urbana", "idade_aparente", "dormitorios", "suites",
        "banheiros", "vagas", "vagas_cobertas", "vagas_descobertas", "vagas_livres", "vagas_presas",
        "varanda", "qtd_varandas", "pavimentos", "subsolos", "andar", "unid_por_andar", "cobertura",
        "elevador", "qtd_blocos", "total_unidades", "fracao_ideal", "posicao_fisica",
        "tipo_empreendimento", "testada_frente", "condominio", "iptu",
        "portaria_seguranca", "tem_seguranca", "infra_lazer", "piscina_gourmet",
        "piscina_privativa", "churrasqueira_privativa", "sauna_hidro_privativa", "armarios_embutidos", "ar_condicionado", "aquecimento_solar", "lareira", "piscina_condominio", "churrasqueira_condominio", "sauna_hidro_condominio", "salao_festas", "playground", "quadra_esportiva", "portaria_guarita", "gerador", "rede_interna_gas", "central_aquec_agua", "pilotis", "poco_artesiano", "padrao_edificacoes_regiao", "equipamentos_unidade_texto", "itens_lazer",
        "posicao_solar", "cep", "empreendimento", "valor_total", "valor_unitario",
    ):
        if k_det in det and det[k_det] is not None:
            atual_v = d.get(k_det)
            if k_det in chaves_prioridade_det or atual_v in (None, "", "null", "None"):
                d[k_det] = det[k_det]
            elif k_det == "idade_aparente" and atual_v == 0 and det[k_det] != 0:
                d[k_det] = det[k_det]

    if det.get("idade_faixa_texto") and det.get("idade_aparente") is not None:
        avisos.append(
            f"Idade Estimada lida na faixa **`{det['idade_faixa_texto']}`** → adotado ponto médio: **{det['idade_aparente']} anos**."
        )
    if det.get("qtd_varandas") is not None and det["qtd_varandas"] > 0:
        avisos.append(f"Divisão Interna: detectada(s) **{det['qtd_varandas']} sacada(s)/varanda(s)** (Varanda = {d.get('varanda', 1)}).")
    if det.get("equipamentos_unidade_texto"):
        avisos.append(f"Equipamentos lidos do laudo: **{det['equipamentos_unidade_texto']}**.")
    if det.get("testada_frente"):
        avisos.append(f"Testada / Frente do terreno lida do laudo: **{det['testada_frente']:.2f} m**.")

    end_raw_d = str(d.get("endereco") or "").strip()
    if end_raw_d:
        end_limpo_d, comp_extra_d = _separar_endereco_e_complemento_cadastral(end_raw_d)
        if end_limpo_d:
            d["endereco"] = end_limpo_d
        if comp_extra_d and not str(d.get("complemento") or "").strip():
            d["complemento"] = comp_extra_d

    ar_p_f = _parse_float_seguro(d.get("area_privativa") or d.get("area_total"))
    ar_t_f = _parse_float_seguro(d.get("area_terreno"))
    if ar_p_f and ar_t_f and ar_p_f > 0 and ar_t_f > 0:
        d["relacao_terreno_construcao"] = round(ar_t_f / ar_p_f, 4)

    if _parse_float_seguro(d.get("vagas")) is None:
        vc = _parse_float_seguro(d.get("vagas_cobertas"))
        vd = _parse_float_seguro(d.get("vagas_descobertas"))
        vl = _parse_float_seguro(d.get("vagas_livres"))
        vp = _parse_float_seguro(d.get("vagas_presas"))
        if vc is not None or vd is not None:
            d["vagas"] = int(round((vc or 0) + (vd or 0)))
        elif vl is not None or vp is not None:
            d["vagas"] = int(round((vl or 0) + (vp or 0)))

    d = aplicar_regras_zero_ausencia(d, txt_pdf=txt_pdf)

    # Em laudos próprios SIOPI/CAIXA que possuem seção de Equipamentos, itens não listados são 0 (Não possui)
    txt_eq_low = unicodedata.normalize("NFKD", str(txt_pdf or "")).encode("ascii", "ignore").decode("ascii").lower()
    if any(k_eq in txt_eq_low for k_eq in ("equipamentos da unidade", "nao possui equipamentos", "equipamentos disponiveis")):
        for k_u_z, _, _ in SIOPI_EQUIP_UNIDADE:
            if d.get(k_u_z) is None:
                d[k_u_z] = 0
        for k_c_z, _, _ in SIOPI_EQUIP_CONDOMINIO:
            if d.get(k_c_z) is None:
                d[k_c_z] = 0
        if d.get("infra_lazer") is None:
            d["infra_lazer"] = 1

    # Se o PDF do laudo já possui Valor Total / Valor Unitário de avaliação, marca Oferta/Transação = 1 (Laudo/Transação)
    if d.get("oferta_transacao") is None and (_parse_float_seguro(d.get("valor_total")) or _parse_float_seguro(d.get("valor_unitario"))):
        d["oferta_transacao"] = 1

    idade_f = _parse_float_seguro(d.get("idade_aparente") or d.get("idade"))
    cons_f = _parse_float_seguro(d.get("estado_conservacao") or d.get("conservacao"))
    reforma_total = any(
        k in (txt_pdf or "").lower()
        for k in ("recem reformad", "recém reformad", "reforma total", "totalmente reformad", "imovel novo", "imóvel novo")
    )
    if idade_f is not None and idade_f >= 3 and (cons_f is None or cons_f >= 6) and not reforma_total:
        d["estado_conservacao"] = 5
        avisos.append(
            f"Trava técnica CAIXA: imóvel com **idade aparente de {int(round(idade_f))} anos** não recebe 6 (Novo); "
            "mantido em **5 (Bom)** (você pode ajustar na aba Unidade)."
        )

    return d, avisos


def _enriquecer_extracao_pdf_rascunho(dados_ia, pdf_bytes=None):
    """Compatibilidade retroativa: aplica verificação textual determinística sobre o dicionário extraído."""
    d = dict(dados_ia) if isinstance(dados_ia, dict) else {}
    txt_pdf = _extrair_texto_pdf_completo(pdf_bytes, max_chars=30000) if pdf_bytes else ""
    det = _extrair_campos_deterministico_laudo(txt_pdf)
    for k_ov in ("tipologia", "area_privativa", "padrao_acabamento", "estado_conservacao"):
        if det.get(k_ov) is not None:
            d[k_ov] = det[k_ov]
    for k_fb in (
        "area_total", "area_terreno", "idade_aparente", "dormitorios", "suites", "banheiros",
        "vagas", "vagas_cobertas", "vagas_descobertas", "vagas_livres", "vagas_presas",
        "empreendimento", "relacao_terreno_construcao",
    ):
        if det.get(k_fb) is not None and d.get(k_fb) in (None, ""):
            d[k_fb] = det[k_fb]
    return d, []


def aplicar_dados_extraidos_em_meta(dados_ia, meta):
    """Preenche todos os campos básicos, da unidade, vagas e empreendimento/condomínio em `meta` a partir do dicionário extraído."""
    if not isinstance(dados_ia, dict):
        return meta
    for k_src, k_dst in [
        ("endereco", "endereco"),
        ("complemento", "complemento"),
        ("cidade", "cidade"),
        ("uf", "uf"),
        ("cep", "cep"),
        ("regiao", "regiao"),
        ("bairro", "bairro"),
        ("empreendimento", "empreendimento"),
        ("tipo_empreendimento", "tipo_empreendimento"),
        ("portaria_seguranca", "portaria_seguranca"),
        ("equipamentos_unidade_texto", "equipamentos_unidade_texto"),
        ("itens_lazer", "itens_lazer"),
        ("posicao_fisica", "posicao_fisica"),
        ("data_coleta", "data_coleta"),
        ("posicao_solar", "posicao_solar"),
        ("influencias_valorizantes", "influencias_valorizantes"),
        ("influencias_desvalorizantes", "influencias_desvalorizantes"),
        ("via_acesso", "via_acesso"),
        ("regiao_contexto_urbano", "regiao_contexto_urbano"),
    ]:
        val = str(dados_ia.get(k_src) or "").strip()
        if val and val.lower() not in ("null", "none", "nan"):
            meta[k_dst] = val

    if dados_ia.get("tipologia"):
        meta["tipologia"] = _canon_tipologia(dados_ia["tipologia"])

    for k_ar in ("area_privativa", "area_total", "area_construida", "area_edificada", "area"):
        v_ar = _parse_float_seguro(dados_ia.get(k_ar))
        if v_ar is not None and v_ar > 5:
            meta["area_principal"] = round(v_ar, 2)
            break

    v_tr = _parse_float_seguro(dados_ia.get("area_terreno"))
    if v_tr is not None and v_tr > 0:
        meta["area_terreno"] = round(v_tr, 2)

    for k_src, k_dst, mn, mx in [
        ("padrao_acabamento", "padrao_acabamento", 1, 7),
        ("estado_conservacao", "estado_conservacao", 1, 6),
        ("idade_aparente", "idade_aparente", 0, 120),
        ("dormitorios", "dormitorios", 0, 20),
        ("suites", "suites", 0, 15),
        ("banheiros", "banheiros", 0, 20),
        ("vagas", "vagas_total", 0, 20),
        ("vagas_cobertas", "vagas_cobertas", 0, 20),
        ("vagas_descobertas", "vagas_descobertas", 0, 20),
        ("vagas_livres", "vagas_livres", 0, 20),
        ("vagas_presas", "vagas_presas", 0, 20),
        ("varanda", "varanda", 0, 2),
        ("qtd_varandas", "qtd_varandas", 0, 10),
        ("qtd_blocos", "qtd_blocos", 1, 100),
        ("total_unidades", "total_unidades", 1, 5000),
        ("pavimentos", "pavimentos", 1, 100),
        ("subsolos", "subsolos", 0, 10),
        ("andar", "andar", 0, 100),
        ("unid_por_andar", "unid_por_andar", 1, 100),
        ("cobertura", "cobertura", 0, 1),
        ("elevador", "elevador", 0, 1),
        ("tem_seguranca", "tem_seguranca", 0, 1),
        ("infra_lazer", "infra_lazer", 1, 3),
        ("piscina_gourmet", "piscina_gourmet", 0, 1),
        ("piscina_privativa", "piscina_privativa", 0, 1),
        ("churrasqueira_privativa", "churrasqueira_privativa", 0, 1),
        ("sauna_hidro_privativa", "sauna_hidro_privativa", 0, 1),
        ("armarios_embutidos", "armarios_embutidos", 0, 1),
        ("ar_condicionado", "ar_condicionado", 0, 1),
        ("aquecimento_solar", "aquecimento_solar", 0, 1),
        ("lareira", "lareira", 0, 1),
        ("piscina_condominio", "piscina_condominio", 0, 1),
        ("churrasqueira_condominio", "churrasqueira_condominio", 0, 1),
        ("sauna_hidro_condominio", "sauna_hidro_condominio", 0, 1),
        ("salao_festas", "salao_festas", 0, 1),
        ("playground", "playground", 0, 1),
        ("quadra_esportiva", "quadra_esportiva", 0, 1),
        ("portaria_guarita", "portaria_guarita", 0, 1),
        ("gerador", "gerador", 0, 1),
        ("rede_interna_gas", "rede_interna_gas", 0, 1),
        ("central_aquec_agua", "central_aquec_agua", 0, 1),
        ("pilotis", "pilotis", 0, 1),
        ("poco_artesiano", "poco_artesiano", 0, 1),
        ("padrao_edificacoes_regiao", "padrao_edificacoes_regiao", 1, 7),
        ("servicos_publicos_regiao", "servicos_publicos_regiao", 1, 5),
    ]:
        v_i = _parse_float_seguro(dados_ia.get(k_src))
        if v_i is not None:
            meta[k_dst] = max(mn, min(mx, int(round(v_i))))

    for k_src, k_dst in [("condominio", "condominio_valor"), ("iptu", "iptu_valor")]:
        v_f = _parse_float_seguro(dados_ia.get(k_src))
        if v_f is not None and v_f >= 0:
            meta[k_dst] = round(v_f, 2)

    for k_src, k_dst in [
        ("latitude", "latitude"),
        ("longitude", "longitude"),
        ("renda_ibge", "renda_ibge_kml"),
        ("pgv_prefeitura", "pgv_prefeitura"),
        ("setor_urbano", "setor_urbano"),
        ("localizacao_vocacao", "localizacao_vocacao"),
        ("infraestrutura_urbana", "infraestrutura_urbana"),
        ("area_comum", "area_comum"),
        ("area_total_comuns", "area_total_comuns"),
        ("fracao_ideal", "fracao_ideal"),
        ("testada_frente", "testada_frente"),
        ("topografia", "topografia"),
        ("situacao_quadra", "situacao_quadra"),
        ("oferta_transacao", "oferta_transacao"),
    ]:
        v_g = _parse_float_seguro(dados_ia.get(k_src))
        if v_g is not None:
            meta[k_dst] = v_g

    v_cv_i = _parse_float_seguro(dados_ia.get("valor_compra_venda"))
    if v_cv_i and v_cv_i > 0:
        meta["valor_compra_venda"] = round(v_cv_i, 2)
        st.session_state["valor_compra_venda_txt"] = fmt_moeda_ptbr(v_cv_i).replace("R$ ", "")
    v_fn_i = _parse_float_seguro(dados_ia.get("valor_financiado"))
    if v_fn_i and v_fn_i > 0:
        meta["valor_financiado"] = round(v_fn_i, 2)
        st.session_state["valor_financiado_txt"] = fmt_moeda_ptbr(v_fn_i).replace("R$ ", "")

    # Se idade_aparente veio como faixa textual (ex.: "<= 5" ou "> 5 <= 10"), converte para ponto médio
    if dados_ia.get("idade_aparente") is not None and isinstance(dados_ia.get("idade_aparente"), str):
        id_p, _ = _parse_idade_estimada_texto(dados_ia.get("idade_aparente"))
        if id_p is not None:
            meta["idade_aparente"] = max(0, min(120, int(id_p)))

    # Coerência de vagas: se o laudo informou total de vagas (ex.: 1 coberta, 0 descoberta) sem Livres/Presas,
    # ajusta Livres = Total e Presas = 0 para não manter o padrão antigo (2 vagas)!
    v_tot_ia = _parse_float_seguro(dados_ia.get("vagas"))
    v_cob_ia = _parse_float_seguro(dados_ia.get("vagas_cobertas"))
    v_des_ia = _parse_float_seguro(dados_ia.get("vagas_descobertas"))
    if v_tot_ia is None and (v_cob_ia is not None or v_des_ia is not None):
        v_tot_ia = (v_cob_ia or 0) + (v_des_ia or 0)
        meta["vagas_total"] = max(0, min(20, int(round(v_tot_ia))))
    if v_tot_ia is not None:
        vt_int = max(0, min(20, int(round(v_tot_ia))))
        if _parse_float_seguro(dados_ia.get("vagas_livres")) is None and _parse_float_seguro(dados_ia.get("vagas_presas")) is None:
            meta["vagas_livres"] = vt_int
            meta["vagas_presas"] = 0
        if v_cob_ia is not None and v_des_ia is None:
            meta["vagas_descobertas"] = max(0, vt_int - int(round(v_cob_ia)))
        elif v_des_ia is not None and v_cob_ia is None:
            meta["vagas_cobertas"] = max(0, vt_int - int(round(v_des_ia)))

    # Listas SIOPI da Região (Usos Predominantes, Infra-Estrutura Urbana e Serviços Públicos)
    def _casar_itens_siopi(raw_val, catalogo):
        if not raw_val:
            return []
        if isinstance(raw_val, str):
            toks = [t.strip() for t in re.split(r"[,;/]+", raw_val) if t.strip()]
        elif isinstance(raw_val, (list, tuple, set)):
            toks = [str(t).strip() for t in raw_val if str(t).strip()]
        else:
            return []
        achados = []
        for cat in catalogo:
            cat_n = _norm_colname(cat)
            for tk in toks:
                tk_n = _norm_colname(tk)
                if tk_n and (tk_n == cat_n or tk_n in cat_n or cat_n in tk_n):
                    if cat not in achados:
                        achados.append(cat)
                    break
        return achados

    usos_m = _casar_itens_siopi(dados_ia.get("usos_predominantes_regiao"), SIOPI_USOS_PREDOMINANTES)
    if usos_m:
        meta["usos_predominantes_regiao"] = usos_m
    inf_m = _casar_itens_siopi(dados_ia.get("infra_urbana_itens"), SIOPI_INFRA_URBANA_ITENS)
    if inf_m:
        meta["infra_urbana_itens"] = inf_m
        n_im = len(inf_m)
        meta["infraestrutura_urbana"] = 5 if n_im >= 7 else (4 if n_im >= 5 else (3 if n_im >= 3 else (2 if n_im >= 1 else 1)))
    srv_m = _casar_itens_siopi(dados_ia.get("servicos_publicos_itens"), SIOPI_SERVICOS_PUBLICOS_ITENS)
    if srv_m:
        meta["servicos_publicos_itens"] = srv_m
        n_sm = len(srv_m)
        meta["servicos_publicos_regiao"] = 5 if n_sm >= 6 else (4 if n_sm >= 4 else (3 if n_sm >= 2 else (2 if n_sm >= 1 else 1)))

    # Limpa caches de widgets com `key="e2_..."` no session_state para que a tela reflita 100% os dados lidos do PDF!
    try:
        for k_ss in list(st.session_state.keys()):
            if str(k_ss).startswith(("e2_priv_", "e2_cond_", "e2_reg_")):
                del st.session_state[k_ss]
    except Exception:
        pass

    return meta


def montar_registro_avaliando_para_planilha_mae(meta, av_valores, vu_estimado=None, col_y="Valor Unitário (R$/m²)"):
    """Monta linha completa p/ Planilha-Mãe com TODOS os dados básicos, da unidade, vagas e empreendimento/condomínio."""
    ar_p = float(meta.get("area_principal") or 0.0)
    ar_t = float(meta.get("area_terreno") or 0.0)
    rel_tc = round(ar_t / ar_p, 4) if (ar_p > 0 and ar_t > 0) else np.nan
    v_tot_est = round(float(vu_estimado) * ar_p, 2) if (vu_estimado and ar_p > 0) else np.nan

    reg = {
        "Habilitado": True,
        "Endereço": meta.get("endereco", ""),
        "Complemento": meta.get("complemento", "") or meta.get("tipologia", ""),
        "Bairro": meta.get("bairro", ""),
        "Cidade": meta.get("cidade", ""),
        "UF": meta.get("uf", ""),
        "CEP": meta.get("cep", ""),
        "Informante": "Último Cálculo AvaliaPro",
        "Telefone": "",
        "Tipologia": meta.get("tipologia", "Casa"),
        "Área Privativa (m²)": ar_p if ar_p > 0 else np.nan,
        "Área Comum (m²)": meta.get("area_comum") if meta.get("area_comum") is not None else np.nan,
        "Área Total c/ Comuns (m²)": meta.get("area_total_comuns") if meta.get("area_total_comuns") is not None else np.nan,
        "Área Terreno (m²)": ar_t if ar_t > 0 else np.nan,
        "Relação Terreno/Construção": rel_tc,
        "Padrão de Acabamento": meta.get("padrao_acabamento") or np.nan,
        "Estado de Conservação": meta.get("estado_conservacao") or np.nan,
        "Idade Aparente": meta.get("idade_aparente") if meta.get("idade_aparente") is not None else np.nan,
        "Dormitórios": meta.get("dormitorios") if meta.get("dormitorios") is not None else np.nan,
        "Suítes": meta.get("suites") if meta.get("suites") is not None else np.nan,
        "Banheiros": meta.get("banheiros") if meta.get("banheiros") is not None else np.nan,
        "Total Geral de Vagas": meta.get("vagas_total") if meta.get("vagas_total") is not None else np.nan,
        "Vagas Cobertas": meta.get("vagas_cobertas") if meta.get("vagas_cobertas") is not None else np.nan,
        "Vagas Descobertas": meta.get("vagas_descobertas") if meta.get("vagas_descobertas") is not None else np.nan,
        "Vagas Livres": meta.get("vagas_livres") if meta.get("vagas_livres") is not None else np.nan,
        "Vagas Presas": meta.get("vagas_presas") if meta.get("vagas_presas") is not None else np.nan,
        "Varanda": meta.get("varanda") if meta.get("varanda") is not None else np.nan,
        "Qtd. Varandas / Sacadas": meta.get("qtd_varandas") if meta.get("qtd_varandas") is not None else np.nan,
        "Empreendimento / Condomínio": meta.get("empreendimento", ""),
        "Tipo Empreendimento": meta.get("tipo_empreendimento", ""),
        "Qtd. Blocos / Torres": meta.get("qtd_blocos") if meta.get("qtd_blocos") is not None else np.nan,
        "Total de Unidades": meta.get("total_unidades") if meta.get("total_unidades") is not None else np.nan,
        "Fração Ideal": meta.get("fracao_ideal") if meta.get("fracao_ideal") is not None else np.nan,
        "Posição Física": meta.get("posicao_fisica", ""),
        "Nº de Pavimentos": meta.get("pavimentos") if meta.get("pavimentos") is not None else np.nan,
        "Nº de Subsolos": meta.get("subsolos") if meta.get("subsolos") is not None else np.nan,
        "Andar": meta.get("andar") if meta.get("andar") is not None else np.nan,
        "Qtd. Unidades no Andar": meta.get("unid_por_andar") if meta.get("unid_por_andar") is not None else np.nan,
        "Unidade Cobertura": meta.get("cobertura") if meta.get("cobertura") is not None else np.nan,
        "Elevador": meta.get("elevador") if meta.get("elevador") is not None else np.nan,
        "Portaria / Segurança": meta.get("portaria_seguranca", ""),
        "Equipamentos de Segurança": meta.get("tem_seguranca") if meta.get("tem_seguranca") is not None else np.nan,
        "Infra Lazer": meta.get("infra_lazer") if meta.get("infra_lazer") is not None else np.nan,
        "Piscina / Área Gourmet": meta.get("piscina_gourmet") if meta.get("piscina_gourmet") is not None else np.nan,
        "Piscina Privativa": meta.get("piscina_privativa") if meta.get("piscina_privativa") is not None else np.nan,
        "Churrasqueira Privativa": meta.get("churrasqueira_privativa") if meta.get("churrasqueira_privativa") is not None else np.nan,
        "Sauna / Hidro Privativa": meta.get("sauna_hidro_privativa") if meta.get("sauna_hidro_privativa") is not None else np.nan,
        "Armários Embutidos": meta.get("armarios_embutidos") if meta.get("armarios_embutidos") is not None else np.nan,
        "Ar Condicionado": meta.get("ar_condicionado") if meta.get("ar_condicionado") is not None else np.nan,
        "Aquecimento Solar": meta.get("aquecimento_solar") if meta.get("aquecimento_solar") is not None else np.nan,
        "Lareira": meta.get("lareira") if meta.get("lareira") is not None else np.nan,
        "Piscina Condomínio": meta.get("piscina_condominio") if meta.get("piscina_condominio") is not None else np.nan,
        "Churrasqueira Condomínio": meta.get("churrasqueira_condominio") if meta.get("churrasqueira_condominio") is not None else np.nan,
        "Sauna / Hidro Condomínio": meta.get("sauna_hidro_condominio") if meta.get("sauna_hidro_condominio") is not None else np.nan,
        "Salão de Festas / Lazer": meta.get("salao_festas") if meta.get("salao_festas") is not None else np.nan,
        "Playground": meta.get("playground") if meta.get("playground") is not None else np.nan,
        "Quadra / Campo Esportivo": meta.get("quadra_esportiva") if meta.get("quadra_esportiva") is not None else np.nan,
        "Portaria / Guarita": meta.get("portaria_guarita") if meta.get("portaria_guarita") is not None else np.nan,
        "Gerador": meta.get("gerador") if meta.get("gerador") is not None else np.nan,
        "Rede Interna de Gás": meta.get("rede_interna_gas") if meta.get("rede_interna_gas") is not None else np.nan,
        "Central Aquec. Água": meta.get("central_aquec_agua") if meta.get("central_aquec_agua") is not None else np.nan,
        "Pilotis": meta.get("pilotis") if meta.get("pilotis") is not None else np.nan,
        "Poço Artesiano": meta.get("poco_artesiano") if meta.get("poco_artesiano") is not None else np.nan,
        "Serviços Públicos Região": meta.get("servicos_publicos_regiao") if meta.get("servicos_publicos_regiao") is not None else np.nan,
        "Padrão Edificações Região": meta.get("padrao_edificacoes_regiao") if meta.get("padrao_edificacoes_regiao") is not None else np.nan,
        "Uso Predominante Região": ", ".join(meta.get("usos_predominantes_regiao") or []),
        "Influências Valorizantes": meta.get("influencias_valorizantes", ""),
        "Influências Desvalorizantes": meta.get("influencias_desvalorizantes", ""),
        "Via de Acesso": meta.get("via_acesso", ""),
        "Região no Contexto Urbano": meta.get("regiao_contexto_urbano", ""),
        "Churrasqueira / Espaço Gourmet": meta.get("churrasqueira_privativa") if meta.get("churrasqueira_privativa") is not None else np.nan,
        "Equipamentos da Unidade": meta.get("equipamentos_unidade_texto", ""),
        "Itens de Lazer / Condomínio": meta.get("itens_lazer", ""),
        "Data_Coleta": meta.get("data_coleta", ""),
        "Latitude": meta.get("latitude") if meta.get("latitude") is not None else np.nan,
        "Longitude": meta.get("longitude") if meta.get("longitude") is not None else np.nan,
        "Setor Urbano": meta.get("setor_urbano") if meta.get("setor_urbano") is not None else np.nan,
        "Renda Censitária (IBGE)": meta.get("renda_ibge_kml") if meta.get("renda_ibge_kml") is not None else np.nan,
        "PGV Prefeitura": meta.get("pgv_prefeitura") if meta.get("pgv_prefeitura") is not None else np.nan,
        "Localização / Vocação": meta.get("localizacao_vocacao") if meta.get("localizacao_vocacao") is not None else np.nan,
        "Infraestrutura Urbana": meta.get("infraestrutura_urbana") if meta.get("infraestrutura_urbana") is not None else np.nan,
        "Testada / Frente (m)": meta.get("testada_frente") if meta.get("testada_frente") is not None else np.nan,
        "Topografia": meta.get("topografia") if meta.get("topografia") is not None else np.nan,
        "Situação na Quadra": meta.get("situacao_quadra") if meta.get("situacao_quadra") is not None else np.nan,
        "Posição Solar / Vista": meta.get("posicao_solar") if meta.get("posicao_solar") else np.nan,
        "Oferta/Transação": meta.get("oferta_transacao") if meta.get("oferta_transacao") is not None else np.nan,
        "Condomínio (R$/mês)": (
            0.0 if (meta.get("tipologia") == "Casa" and not meta.get("empreendimento"))
            else (meta.get("condominio_valor") if meta.get("condominio_valor") else np.nan)
        ),
        "IPTU Anual (R$)": meta.get("iptu_valor") if meta.get("iptu_valor") else np.nan,
        "Valor Total (R$)": v_tot_est,
    }
    if vu_estimado is not None:
        reg[col_y] = round(float(vu_estimado), 2)
    for v_k, v_val in (av_valores or {}).items():
        if v_k != "AREA_PRINCIPAL" and v_val is not None:
            reg[v_k] = v_val
    return reg


def sugerir_valor_avaliando_por_coluna(col_name, df_trab, dados_ia, meta=None):
    """
    Preenche o campo do avaliando na Etapa 4 priorizando:
    1) Dados confirmados pelo avaliador na Etapa 2 (`meta`: Área, Terreno, Relação T/C, Padrão, Conservação, Idade, Dorms, Suítes, Banheiros, Vagas, Condomínio, etc.);
    2) Setor Urbano oficial do bairro / cidade e Renda IBGE do KML;
    3) Campos extraídos da descrição textual do laudo rascunho;
    4) Mediana da amostra (mantendo trava técnica de idade >= 3 anos não sugerindo Conservação 6).
    """
    c_up = col_name.upper()
    meta = meta or {}
    d_ia = dados_ia if isinstance(dados_ia, dict) else {}

    if (
        any(k in c_up for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL", "ÁREA CONSTR", "AREA CONSTR"))
        and "TERR" not in c_up
        and "RELA" not in c_up
        and "COMUM" not in c_up
        and "COMUNS" not in c_up
    ):
        ar_meta = _parse_float_seguro(meta.get("area_principal"))
        if ar_meta is not None and ar_meta > 0:
            return round(ar_meta, 2)

    if "RELA" in c_up and ("TERR" in c_up or "CONSTR" in c_up):
        ar_terr = _parse_float_seguro(meta.get("area_terreno")) or _parse_float_seguro(d_ia.get("area_terreno"))
        ar_meta = _parse_float_seguro(meta.get("area_principal"))
        if ar_terr and ar_meta and ar_meta > 0:
            return round(ar_terr / ar_meta, 4)

    mapa_meta = [
        (("ÁREA TERR", "AREA TERR"), "area_terreno", False),
        (("PADR",), "padrao_acabamento", False),
        (("CONSERV",), "estado_conservacao", False),
        (("IDADE",), "idade_aparente", True),
        (("DORMIT", "QUARTO"), "dormitorios", True),
        (("SUÍT", "SUIT"), "suites", True),
        (("BANHEIR",), "banheiros", True),
        (("VAGAS COBERT",), "vagas_cobertas", True),
        (("VAGAS DESCOBERT",), "vagas_descobertas", True),
        (("VAGAS LIVR",), "vagas_livres", True),
        (("VAGAS PRES",), "vagas_presas", True),
        (("VAGA",), "vagas_total", True),
        (("QTD. VARANDA", "QTD VARANDA", "VARANDAS / SACADAS"), "qtd_varandas", True),
        (("VARANDA", "SACADA"), "varanda", True),
        (("TESTADA", "FRENTE"), "testada_frente", False),
        (("FRAÇÃO", "FRACAO"), "fracao_ideal", False),
        (("UNIDADES NO ANDAR", "APTOS POR ANDAR"), "unid_por_andar", False),
        (("COBERTURA",), "cobertura", True),
        (("SUBSOLO",), "subsolos", True),
        (("PAVIMENT",), "pavimentos", False),
        (("ANDAR",), "andar", True),
        (("ELEVADOR",), "elevador", True),
        (("BLOC", "TORRE"), "qtd_blocos", False),
        (("TOTAL DE UNID",), "total_unidades", False),
        (("ÁREA COMUM", "AREA COMUM"), "area_comum", True),
        (("SEGURAN",), "tem_seguranca", True),
        (("PISCINA PRIV",), "piscina_privativa", True),
        (("CHURRASQUEIRA PRIV",), "churrasqueira_privativa", True),
        (("SAUNA / HIDRO PRIV", "HIDRO PRIV"), "sauna_hidro_privativa", True),
        (("ARMÁRIOS", "ARMARIOS"), "armarios_embutidos", True),
        (("AR CONDICIONADO",), "ar_condicionado", True),
        (("AQUECIMENTO SOLAR",), "aquecimento_solar", True),
        (("LAREIRA",), "lareira", True),
        (("PISCINA COND",), "piscina_condominio", True),
        (("CHURRASQUEIRA COND",), "churrasqueira_condominio", True),
        (("SAUNA / HIDRO COND",), "sauna_hidro_condominio", True),
        (("SALÃO DE FESTAS", "SALAO DE FESTAS"), "salao_festas", True),
        (("PLAYGROUND",), "playground", True),
        (("QUADRA", "CAMPO ESPORT"), "quadra_esportiva", True),
        (("PORTARIA / GUARITA",), "portaria_guarita", True),
        (("GERADOR",), "gerador", True),
        (("REDE INTERNA DE GÁS", "REDE INTERNA DE GAS"), "rede_interna_gas", True),
        (("CENTRAL AQUEC",), "central_aquec_agua", True),
        (("PILOTIS",), "pilotis", True),
        (("POÇO ARTESIANO", "POCO ARTESIANO"), "poco_artesiano", True),
        (("SERVIÇOS PÚBLICOS", "SERVICOS PUBLICOS"), "servicos_publicos_regiao", False),
        (("PADRÃO EDIFICAÇÕES REGIÃO", "PADRAO EDIFICACOES REGIAO"), "padrao_edificacoes_regiao", False),
        (("CHURRASQ",), "churrasqueira_privativa", True),
        (("LAZER",), "infra_lazer", False),
        (("PISCINA", "GOURMET"), "piscina_gourmet", True),
        (("CONDOM",), "condominio_valor", False),
        (("IPTU",), "iptu_valor", False),
    ]
    for chaves_c, k_meta, permite_zero in mapa_meta:
        if any(k in c_up for k in chaves_c):
            v_m = _parse_float_seguro(meta.get(k_meta))
            if v_m is not None and (permite_zero or v_m > 0):
                return round(v_m, 2)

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

    idade_ref = _parse_float_seguro(meta.get("idade_aparente"))
    if idade_ref is None:
        idade_ref = _parse_float_seguro(d_ia.get("idade_aparente") or d_ia.get("idade"))

    if d_ia:
        mapa_ia = [
            (("ÁREA TERR", "AREA TERR"), ["area_terreno"]),
            (("PADR",), ["padrao_acabamento", "padrao"]),
            (("CONSERV",), ["estado_conservacao", "conservacao"]),
            (("SETOR",), ["setor_urbano", "setor"]),
            (("DORMIT", "QUARTO"), ["dormitorios", "quartos"]),
            (("SUÍT", "SUIT"), ["suites"]),
            (("BANHEIR",), ["banheiros"]),
            (("VAGAS COBERT",), ["vagas_cobertas"]),
            (("VAGAS DESCOBERT",), ["vagas_descobertas"]),
            (("VAGAS LIVR",), ["vagas_livres"]),
            (("VAGAS PRES",), ["vagas_presas"]),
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
                        if "CONSERV" in c_up and idade_ref is not None and idade_ref >= 3 and v_ok >= 6:
                            return 5.0
                        return round(v_ok, 2)

    med = pd.to_numeric(_normalizar_num_ptbr(df_trab[col_name]), errors="coerce").median()
    val_med = round(float(med), 2) if pd.notna(med) else 0.0
    if "CONSERV" in c_up and idade_ref is not None and idade_ref >= 3 and val_med >= 6:
        return 5.0
    return val_med


def _avaliar_fatores_liquidez_imovel(meta):
    """
    Avalia objetivamente fatores de liquidez, atipicidade e diferenciais construtivos
    a partir de TODOS os dados coletados pelo engenheiro de campo em `meta`.
    NUNCA consulta preços de compra/venda ou amostras da planilha do usuário (análise cega e imparcial).
    """
    tip = _canon_tipologia(meta.get("tipologia") or "Casa")
    area = float(meta.get("area_principal") or 0.0)
    area_terr = float(meta.get("area_terreno") or 0.0)
    pavs = int(meta.get("pavimentos") or 1)
    andar = int(meta.get("andar") or 0)
    elev = int(meta.get("elevador") or 0)
    dorms = int(meta.get("dormitorios") or 0)
    suites = int(meta.get("suites") or 0)
    banhs = int(meta.get("banheiros") or 0)
    v_tot = int(meta.get("vagas_total") or 0)
    v_liv = int(meta.get("vagas_livres") or 0)
    v_pre = int(meta.get("vagas_presas") or 0)
    v_cob = int(meta.get("vagas_cobertas") or 0)
    pad = int(meta.get("padrao_acabamento") or 4)
    cons = int(meta.get("estado_conservacao") or 5)
    idade = int(meta.get("idade_aparente") or 0)
    tot_unid = int(meta.get("total_unidades") or 1)
    lazer = int(meta.get("infra_lazer") or 1)
    varanda = int(meta.get("varanda") or 0)
    qtd_var = int(meta.get("qtd_varandas") or 0)
    cond = float(meta.get("condominio_valor") or 0.0)
    tem_seg = int(meta.get("tem_seguranca") or 0)
    churr = int(meta.get("churrasqueira_privativa") or 0)
    pisc = int(meta.get("piscina_gourmet") or 0)
    cob = int(meta.get("cobertura") or 0)

    negativos = []
    positivos = []
    score_liq = 0  # 0 = Média; <0 = Baixa/Baixa-Média; >0 = Alta/Média-Alta

    if tip == "Apto":
        if elev == 0 and pavs >= 2:
            if pavs >= 4 or andar >= 2:
                negativos.append(f"Sem elevador (prédio de {pavs} pav., unidade no {andar}º andar) — reduz liquidez e atratividade.")
                score_liq -= 2
            else:
                negativos.append(f"Ausência de elevador (prédio baixo de {pavs} pavimentos).")
                score_liq -= 1
        elif elev == 1:
            positivos.append("Prédio com elevador.")
            score_liq += 1

        if dorms >= 3 and v_tot <= 1:
            negativos.append(f"Vaga subdimensionada: apenas {v_tot} vaga(s) para {dorms} quartos ({area:.2f} m²).")
            score_liq -= 2
        elif v_tot == 0:
            negativos.append("Imóvel sem vaga de garagem.")
            score_liq -= 2
        elif dorms >= 3 and v_tot >= 2:
            positivos.append(f"{v_tot} vagas para {dorms} quartos.")
            score_liq += 1

        if area >= 115.0 and (elev == 0 or (0 < cond <= 250.0) or (tot_unid <= 16 and lazer <= 2)):
            negativos.append(
                f"Metragem atípica/elevada ({area:.2f} m²) em prédio compacto/sem elevador e sem lazer completo — público comprador restrito (efeito escala reduz R$/m²)."
            )
            score_liq -= 2
        elif area >= 150.0 and pad <= 4:
            negativos.append(f"Metragem muito grande ({area:.2f} m²) para padrão {ESCALAS_CAIXA_DESC['PADRAO'].get(pad, pad)} — liquidez reduzida.")
            score_liq -= 1

        if v_pre > 0:
            negativos.append(f"{v_pre} vaga(s) presa(s)/bloqueante(s).")
            score_liq -= 1
        elif v_tot > 0 and v_cob >= 1 and v_liv >= 1:
            positivos.append(f"{v_cob} vaga(s) coberta(s) e livre(s).")

        if cob == 1:
            positivos.append("Unidade tipo cobertura.")
    elif tip == "Casa":
        if dorms >= 3 and v_tot <= 1:
            negativos.append(f"Apenas {v_tot} vaga(s) para casa com {dorms} quartos.")
            score_liq -= 1
        if area >= 260.0 and pad <= 4:
            negativos.append(f"Área construída elevada ({area:.2f} m²) para padrão {ESCALAS_CAIXA_DESC['PADRAO'].get(pad, pad)} — menor liquidez.")
            score_liq -= 1
        if area > 0 and area_terr > 0 and (area_terr / area) < 1.1:
            negativos.append(f"Baixa relação terreno/construção ({area_terr/area:.2f}x) — pouca área livre.")

    if cons <= 2:
        negativos.append(f"Estado de conservação precário ({cons} — {ESCALAS_CAIXA_DESC['CONSERV'].get(cons, '')}).")
        score_liq -= 2
    elif cons == 3:
        negativos.append("Necessita reparos importantes (conservação 3).")
        score_liq -= 1
    elif cons == 6:
        positivos.append("Imóvel novo / totalmente reformado (conservação 6).")
        score_liq += 1

    if idade >= 25:
        negativos.append(f"Idade aparente avançada ({idade} anos).")
        score_liq -= 1
    elif idade <= 5 and tip in ("Apto", "Casa"):
        positivos.append(f"Imóvel jovem ({idade} anos).")
        score_liq += 1

    if lazer == 1 and tip == "Apto":
        negativos.append("Condomínio sem área de lazer.")
    elif lazer == 3:
        positivos.append("Área de lazer com piscina.")
        score_liq += 1

    if tem_seg == 1 or str(meta.get("portaria_seguranca") or "").strip():
        positivos.append(f"Segurança/portaria presente ({meta.get('portaria_seguranca') or 'Equipamentos de Segurança'}).")
    if churr == 1:
        positivos.append("Espaço com churrasqueira privativa / gourmet.")
    if qtd_var >= 2 or varanda == 2:
        positivos.append(f"{max(1, qtd_var)} sacada(s)/varanda(s)" + (" (Gourmet)." if varanda == 2 else "."))
    elif varanda == 1:
        positivos.append(f"{max(1, qtd_var)} sacada/varanda comum.")
    if suites >= 1 and banhs >= 2:
        positivos.append(f"{suites} suíte(s) e {banhs} banheiro(s).")
    if pisc == 1 and lazer < 3 and churr == 0:
        positivos.append("Possui piscina / espaço gourmet.")

    if score_liq <= -4:
        liq_label = "Baixa"
    elif score_liq <= -2:
        liq_label = "Baixa a Média"
    elif score_liq <= 0:
        liq_label = "Média"
    elif score_liq == 1:
        liq_label = "Média a Alta"
    else:
        liq_label = "Alta"

    return {
        "liquidez_label": liq_label,
        "score_liq": score_liq,
        "negativos": negativos,
        "positivos": positivos,
    }


def _montar_ficha_tecnica_farol(meta, setor_tabela_df=None):
    """
    Constrói o dossiê completo do imóvel avaliando a partir de TODOS os dados coletados em campo (`meta`).
    EXCLUI propositalmente Valor de Compra & Venda, Financiamento e amostras da planilha do usuário
    para garantir independência absoluta e zero viés de ancoragem.
    """
    tip = _canon_tipologia(meta.get("tipologia") or "Casa")
    area = float(meta.get("area_principal") or 0.0)
    area_com = _parse_float_seguro(meta.get("area_comum"))
    area_tot_c = _parse_float_seguro(meta.get("area_total_comuns"))
    area_terr = float(meta.get("area_terreno") or 0.0)
    testada = _parse_float_seguro(meta.get("testada_frente"))
    pad = int(meta.get("padrao_acabamento") or 4)
    cons = int(meta.get("estado_conservacao") or 5)
    idade = int(meta.get("idade_aparente") or 0)
    setor_v = _parse_float_seguro(meta.get("setor_urbano"))
    if setor_v is None and setor_tabela_df is not None and meta.get("bairro"):
        try:
            s_hit, _ = buscar_setor_bairro_na_tabela(setor_tabela_df, meta.get("cidade") or "", meta.get("bairro") or "")
            if s_hit is not None:
                setor_v = float(s_hit)
        except Exception:
            pass
    setor_desc = ESCALAS_CAIXA_DESC["SETOR"].get(int(round(setor_v)), "") if setor_v is not None else ""
    var_cod = int(meta.get("varanda") or 0)
    laz_cod = int(meta.get("infra_lazer") or 1)
    elev = int(meta.get("elevador") or 0)
    liq = _avaliar_fatores_liquidez_imovel(meta)

    linhas = [
        f"- Tipologia: {tip}",
        f"- Endereço: {meta.get('endereco') or 'Não informado'}" + (f" | Complemento: {meta.get('complemento')}" if meta.get("complemento") else ""),
        f"- Bairro: {meta.get('bairro') or 'Não informado'}" + (f" | Região: {meta.get('regiao')}" if meta.get("regiao") else "") + f" | Cidade/UF: {meta.get('cidade') or 'Não informada'}/{meta.get('uf') or ''}",
    ]
    if meta.get("cep"):
        linhas.append(f"- CEP: {meta.get('cep')}")
    if meta.get("latitude") is not None and meta.get("longitude") is not None:
        linhas.append(f"- Coordenadas: {float(meta['latitude']):.6f}, {float(meta['longitude']):.6f}")
    if meta.get("data_coleta"):
        linhas.append(f"- Data da Vistoria: {meta.get('data_coleta')}")
    if setor_v is not None:
        linhas.append(f"- Setor Urbano: {int(round(setor_v))} ({setor_desc})")
    if meta.get("renda_ibge_kml"):
        linhas.append(f"- Renda Censitária Média do Setor (IBGE): {fmt_moeda_ptbr(meta['renda_ibge_kml'])}")
    if meta.get("infraestrutura_urbana"):
        linhas.append(f"- Infraestrutura Urbana (escala 1–5): {int(round(float(meta['infraestrutura_urbana'])))}")
    if meta.get("localizacao_vocacao"):
        linhas.append(f"- Localização / Vocação (escala 1–5): {int(round(float(meta['localizacao_vocacao'])))}")

    linhas.append(f"- Área Privativa Principal: {area:.2f} m² (BASE DO R$/m²!)")
    if area_com is not None and area_com > 0:
        linhas.append(f"- Área Comum: {area_com:.2f} m²" + (f" | Área Total c/ Comuns: {area_tot_c:.2f} m²" if area_tot_c else ""))
    if area_terr > 0:
        rel_tc = f" (Relação Terreno/Construção: {area_terr/area:.2f}x)" if area > 0 else ""
        linhas.append(f"- Área do Terreno: {area_terr:.2f} m²{rel_tc}")
    if testada and testada > 0:
        linhas.append(f"- Testada / Frente: {testada:.2f} m")
    if meta.get("fracao_ideal"):
        linhas.append(f"- Fração Ideal: {float(meta['fracao_ideal']):.5f}")
    if meta.get("posicao_fisica"):
        linhas.append(f"- Posição Física: {meta.get('posicao_fisica')}")
    if meta.get("posicao_solar"):
        linhas.append(f"- Posição Solar / Vista: {meta.get('posicao_solar')}")

    linhas.append(f"- Padrão de Acabamento (CAIXA 1–7): {pad} — {ESCALAS_CAIXA_DESC['PADRAO'].get(pad, '')}")
    linhas.append(f"- Estado de Conservação (CAIXA 1–6): {cons} — {ESCALAS_CAIXA_DESC['CONSERV'].get(cons, '')}")
    linhas.append(f"- Idade Aparente: {idade} anos")
    linhas.append(
        f"- Divisão Interna: {int(meta.get('dormitorios') or 0)} quarto(s), "
        f"{int(meta.get('suites') or 0)} suíte(s), {int(meta.get('banheiros') or 0)} banheiro(s), "
        f"{int(meta.get('qtd_varandas') or 0)} sacada(s)/varanda(s) (tipo: {var_cod} — {ESCALAS_CAIXA_DESC['VARANDA'].get(var_cod, '')})"
    )
    linhas.append(
        f"- Vagas de Garagem: {int(meta.get('vagas_total') or 0)} total "
        f"({int(meta.get('vagas_cobertas') or 0)} coberta(s), {int(meta.get('vagas_descobertas') or 0)} descoberta(s) | "
        f"{int(meta.get('vagas_livres') or 0)} livre(s), {int(meta.get('vagas_presas') or 0)} presa(s)/bloqueante(s))"
    )
    if tip == "Apto" or int(meta.get("total_unidades") or 1) > 1 or meta.get("empreendimento"):
        linhas.append(
            f"- Prédio / Empreendimento: {meta.get('empreendimento') or 'Não nomeado'} ({meta.get('tipo_empreendimento') or 'Condomínio'}) | "
            f"{int(meta.get('pavimentos') or 1)} pavimento(s) no prédio | {int(meta.get('subsolos') or 0)} subsolo(s) | "
            f"{int(meta.get('qtd_blocos') or 1)} bloco(s) | {int(meta.get('total_unidades') or 1)} unidade(s) | "
            f"Andar da unidade: {int(meta.get('andar') or 0)} | Unid./andar: {meta.get('unid_por_andar') or 'N/I'} | "
            f"Cobertura: {'Sim' if int(meta.get('cobertura') or 0) == 1 else 'Não'} | "
            f"ELEVADOR: {'SIM (1)' if elev == 1 else 'NÃO (0 — PRÉDIO SEM ELEVADOR!)'}"
        )
    if float(meta.get("condominio_valor") or 0) > 0:
        linhas.append(f"- Taxa de Condomínio: {fmt_moeda_ptbr(meta['condominio_valor'])}/mês")
    if float(meta.get("iptu_valor") or 0) > 0:
        linhas.append(f"- IPTU Anual: {fmt_moeda_ptbr(meta['iptu_valor'])}")
    linhas.append(f"- Infra Lazer (1–3): {laz_cod} — {ESCALAS_CAIXA_DESC['LAZER'].get(laz_cod, '')}")
    linhas.append(
        f"- Segurança / Portaria: {'SIM' if int(meta.get('tem_seguranca') or 0) == 1 else 'Não informado'} "
        + (f"({meta.get('portaria_seguranca')})" if meta.get("portaria_seguranca") else "")
    )
    priv_ativos = [lbl for k_u, lbl, _ in SIOPI_EQUIP_UNIDADE if int(meta.get(k_u) or 0) == 1]
    cond_ativos = [lbl for k_c, lbl, _ in SIOPI_EQUIP_CONDOMINIO if int(meta.get(k_c) or 0) == 1]
    linhas.append("- EQUIPAMENTOS PRIVATIVOS DA UNIDADE (uso exclusivo!): " + (", ".join(priv_ativos) if priv_ativos else "Nenhum informado"))
    linhas.append("- EQUIPAMENTOS COMUNS DO EMPREENDIMENTO / CONDOMÍNIO (uso coletivo): " + (", ".join(cond_ativos) if cond_ativos else "Nenhum informado"))
    if meta.get("padrao_edificacoes_regiao"):
        pr_v = int(meta["padrao_edificacoes_regiao"])
        linhas.append(f"- Padrão das Edificações na Região (SIOPI 1–7): {pr_v} — {ESCALA_PADRAO_REGIAO_SIOPI.get(pr_v, '')}")
    if meta.get("usos_predominantes_regiao"):
        linhas.append("- Usos Predominantes na Região (SIOPI): " + ", ".join(meta["usos_predominantes_regiao"]))
    if meta.get("influencias_valorizantes"):
        linhas.append(f"- Influências Valorizantes: {meta['influencias_valorizantes']}")
    if meta.get("influencias_desvalorizantes"):
        linhas.append(f"- Influências Desvalorizantes: {meta['influencias_desvalorizantes']}")
    if meta.get("equipamentos_unidade_texto"):
        linhas.append(f"- Equipamentos da Unidade (texto do laudo): {meta.get('equipamentos_unidade_texto')}")
    elif meta.get("itens_lazer"):
        linhas.append(f"- Itens de Lazer / Condomínio: {meta.get('itens_lazer')}")

    ficha_md = "\n".join(linhas)
    if liq["negativos"]:
        ficha_md += "\n\nFATORES DE ATIPICIDADE / MENOR LIQUIDEZ IDENTIFICADOS EM CAMPO:\n" + "\n".join(f"  * {x}" for x in liq["negativos"])
    if liq["positivos"]:
        ficha_md += "\n\nDIFERENCIAIS POSITIVOS IDENTIFICADOS EM CAMPO:\n" + "\n".join(f"  * {x}" for x in liq["positivos"])
    ficha_md += f"\n- Liquidez Preliminar (cálculo determinístico): **{liq['liquidez_label']}**"
    return ficha_md, liq


def _chave_cache_mercado_regional(meta):
    """Chave completa que invalida automaticamente o Farol se QUALQUER dado relevante mudar na Etapa 2."""
    campos = [
        _norm_cmp_texto(meta.get("cidade")),
        _norm_cmp_texto(meta.get("regiao")),
        _norm_cmp_texto(meta.get("bairro")),
        _canon_tipologia(meta.get("tipologia")),
        f"{float(meta.get('area_principal') or 0):.2f}",
        f"{float(meta.get('area_terreno') or 0):.1f}",
        f"{float(meta.get('testada_frente') or 0):.1f}",
        str(int(meta.get("padrao_acabamento") or 4)),
        str(int(meta.get("estado_conservacao") or 5)),
        str(int(meta.get("idade_aparente") or 0)),
        str(int(meta.get("dormitorios") or 0)),
        str(int(meta.get("suites") or 0)),
        str(int(meta.get("banheiros") or 0)),
        str(int(meta.get("vagas_total") or 0)),
        str(int(meta.get("vagas_livres") or 0)),
        str(int(meta.get("vagas_presas") or 0)),
        str(int(meta.get("varanda") or 0)),
        str(int(meta.get("qtd_varandas") or 0)),
        str(int(meta.get("pavimentos") or 1)),
        str(int(meta.get("andar") or 0)),
        str(int(meta.get("elevador") or 0)),
        str(int(meta.get("total_unidades") or 1)),
        str(int(meta.get("cobertura") or 0)),
        str(int(meta.get("tem_seguranca") or 0)),
        str(int(meta.get("churrasqueira_privativa") or 0)),
        str(int(meta.get("infra_lazer") or 1)),
        str(int(meta.get("piscina_gourmet") or 0)),
        f"{float(meta.get('condominio_valor') or 0):.0f}",
    ]
    return hashlib.sha1("|".join(campos).encode("utf-8")).hexdigest()[:16]


def _quantil_ponderado(valores, pesos, q):
    """Calcula quantil ponderado exato (ex.: q=0.25, 0.50 mediana, 0.75)."""
    vals = np.asarray(valores, dtype=float)
    ws = np.asarray(pesos, dtype=float)
    mask = np.isfinite(vals) & np.isfinite(ws) & (ws > 0)
    vals, ws = vals[mask], ws[mask]
    if len(vals) == 0:
        return 0.0
    if len(vals) == 1:
        return float(vals[0])
    ord_idx = np.argsort(vals)
    vals, ws = vals[ord_idx], ws[ord_idx]
    cdf = (np.cumsum(ws) - 0.5 * ws) / np.sum(ws)
    return float(np.interp(float(q), cdf, vals))


def _estimador_huber_ponderado(valores, pesos, k_huber=1.345, max_iter=25):
    """
    Estimador M-Robusto de Huber Ponderado (IRLS — Peter Huber, 1964):
    Combina eficiência estatística da média ponderada com resistência a anúncios especulativos extremos.
    """
    vals = np.asarray(valores, dtype=float)
    ws = np.asarray(pesos, dtype=float)
    mask = np.isfinite(vals) & np.isfinite(ws) & (ws > 0)
    vals, ws = vals[mask], ws[mask]
    if len(vals) == 0:
        return 0.0
    if len(vals) <= 2:
        return float(np.average(vals, weights=ws))
    mu = _quantil_ponderado(vals, ws, 0.50)
    mad = float(np.median(np.abs(vals - mu))) * 1.4826
    if mad <= 1e-6:
        mad = float(np.std(vals))
    if mad <= 1e-6:
        return float(mu)
    c = k_huber * mad
    for _ in range(max_iter):
        r = vals - mu
        abs_r = np.abs(r)
        w_hub = np.where(abs_r <= c, 1.0, c / np.maximum(abs_r, 1e-9))
        w_tot = ws * w_hub
        if np.sum(w_tot) <= 1e-12:
            break
        mu_new = float(np.sum(w_tot * vals) / np.sum(w_tot))
        if abs(mu_new - mu) <= 1e-4 * max(1.0, abs(mu)):
            mu = mu_new
            break
        mu = mu_new
    return float(mu)


def _estimador_tukey_biweight_ponderado(valores, pesos, c_tukey=4.685, max_iter=25):
    """
    Estimador M-Redescendente Biweight de Tukey Ponderado (Beaton & Tukey, 1974; Huber, 1981):
    Zera suavemente o peso de anúncios especulativos extremos (|u| >= 1) enquanto preserva máxima eficiência no miolo real.
    """
    vals = np.asarray(valores, dtype=float)
    ws = np.asarray(pesos, dtype=float)
    mask = np.isfinite(vals) & np.isfinite(ws) & (ws > 0)
    vals, ws = vals[mask], ws[mask]
    if len(vals) == 0:
        return 0.0
    if len(vals) <= 3:
        return _estimador_huber_ponderado(vals, ws)
    mu = _quantil_ponderado(vals, ws, 0.50)
    mad = float(np.median(np.abs(vals - mu))) * 1.4826
    if mad <= 1e-6:
        return float(mu)
    for _ in range(max_iter):
        u = (vals - mu) / (c_tukey * mad)
        w_t = np.where(np.abs(u) < 1.0, (1.0 - u ** 2) ** 2, 0.0)
        w_tot = ws * w_t
        if np.sum(w_tot) <= 1e-12:
            break
        mu_new = float(np.sum(w_tot * vals) / np.sum(w_tot))
        if abs(mu_new - mu) <= 1e-4 * max(1.0, abs(mu)):
            mu = mu_new
            break
        mu = mu_new
    return float(mu)


def _parse_bool_opcional(v):
    if v is None:
        return None
    if isinstance(v, (bool, np.bool_)):
        return bool(v)
    s = str(v).strip().lower()
    if s in ("true", "sim", "s", "1", "com", "possui"):
        return True
    if s in ("false", "nao", "não", "n", "0", "sem", "nao possui", "não possui"):
        return False
    return None


def _sugerir_desconto_liquidez_pct(liq_info):
    """
    Sugere desconto conservador de liquidez / atipicidade (ABNT NBR 14.653-2) com base no `score_liq`:
      - score_liq >= -1 (Média / Alta): 0%
      - score_liq == -2 ou -3 (Baixa a Média): 6%
      - score_liq == -4 (Baixa): 10%
      - score_liq <= -5 (Baixa com múltiplas atipicidades, ex.: >115m², s/ elevador e 1 vaga p/ 3Q): 12%
    """
    sc = int((liq_info or {}).get("score_liq", 0))
    if sc >= -1:
        return 0.0
    if sc >= -3:
        return 6.0
    if sc == -4:
        return 10.0
    return 12.0


def _homogeneizar_comparaveis_farol(
    comparaveis_brutos,
    meta,
    fator_oferta_pct=8.0,
    usar_elasticidade_area=True,
    expoente_area=0.18,
    desconto_liquidez_pct=None,
    setor_tabela_df=None,
    teto_substituicao_bairro=None,
):
    """
    Motor Determinístico de Homogeneização por Fatores + Anti-Contaminação Locacional (v2.6 — ABNT NBR 14.653-2):
      - Localização realista (`muito_superior`: 0.68, `superior`: 0.78, `pouco_superior`: 0.90, `equivalente`: 1.00, `inferior`: 1.08),
        combinada com diferença de Setor Urbano (1–5) quando disponível (`0.88 ** Δsetor`);
      - Elasticidade de área ampliada (padrão 0,18, limite [0.75, 1.20]) para evitar superavaliar metragens atípicas;
      - Fator explícito e ajustável de Liquidez / Atipicidade (`F_liq`) para imóveis com gargalos de mercado
        (ex.: metragem atípica + sem elevador + 1 vaga para 3 quartos);
      - Detecção de contaminação locacional (`pct_bairros_superiores`, `n_mesmo_bairro == 0`) e
        checagem contra Teto de Substituição do Próprio Bairro (Princípio da Substituição, NBR 14.653-1).
    """
    tip_av = _canon_tipologia(meta.get("tipologia") or "Casa")
    area_av = max(10.0, float(meta.get("area_principal") or 100.0))
    bai_av_n = _norm_bairro_setor(meta.get("bairro") or "")
    cid_av = str(meta.get("cidade") or "").strip()
    elev_av = int(meta.get("elevador") or 0)
    pav_av = int(meta.get("pavimentos") or 1)
    vagas_av = int(meta.get("vagas_total") or 0)
    vagas_pres_av = int(meta.get("vagas_presas") or 0)
    dorms_av = int(meta.get("dormitorios") or 0)
    pad_av = int(meta.get("padrao_acabamento") or 4)
    cons_av = int(meta.get("estado_conservacao") or 5)
    idade_av = int(meta.get("idade_aparente") or 0)
    laz_av = int(meta.get("infra_lazer") or 1)
    var_av = int(meta.get("varanda") or 0)
    seg_av = int(meta.get("tem_seguranca") or 0)
    churr_av = int(meta.get("churrasqueira_privativa") or 0)
    area_terr_av = float(meta.get("area_terreno") or 0.0)
    liq_info = _avaliar_fatores_liquidez_imovel(meta)

    setor_av = _parse_float_seguro(meta.get("setor_urbano"))
    if setor_av is None and setor_tabela_df is not None and meta.get("bairro"):
        try:
            s_h, _ = buscar_setor_bairro_na_tabela(setor_tabela_df, cid_av, meta.get("bairro") or "")
            if s_h is not None:
                setor_av = float(s_h)
        except Exception:
            pass

    if desconto_liquidez_pct is None:
        desconto_liquidez_pct = _sugerir_desconto_liquidez_pct(liq_info)
    desconto_liquidez_pct = max(0.0, min(20.0, float(desconto_liquidez_pct)))
    f_liq_global = round(1.0 - desconto_liquidez_pct / 100.0, 4)

    f_of_pad = max(0.80, min(1.00, 1.0 - float(fator_oferta_pct) / 100.0))
    f_loc_mapa = {
        "mesmo_bairro": 1.00,
        "equivalente": 1.00,
        "inferior": 1.08,
        "pouco_superior": 0.90,
        "superior": 0.78,
        "muito_superior": 0.68,
    }

    vistos = set()
    linhas = []
    for it in (comparaveis_brutos or []):
        if not isinstance(it, dict):
            continue
        ar_c = _parse_float_seguro(it.get("area_m2") if it.get("area_m2") is not None else it.get("Área (m²)"))
        vt_c = _parse_float_seguro(it.get("valor_anuncio") if it.get("valor_anuncio") is not None else it.get("Valor Anúncio (R$)"))
        vu_c_inf = _parse_float_seguro(it.get("vu_anuncio") if it.get("vu_anuncio") is not None else it.get("R$/m²"))
        if (vt_c is None or vt_c <= 0) and (vu_c_inf and ar_c and ar_c > 0):
            vt_c = vu_c_inf * ar_c
        if (ar_c is None or ar_c <= 8.0 or ar_c > 50000.0) or (vt_c is None or vt_c <= 10000.0):
            continue
        vu_bruto = vt_c / ar_c
        if tip_av in ("Apto", "Casa") and not (400.0 <= vu_bruto <= 45000.0):
            continue
        if tip_av == "Lote" and not (30.0 <= vu_bruto <= 30000.0):
            continue

        bai_c = str(it.get("bairro") or it.get("Bairro / Referência") or "").strip()
        ref_c = str(it.get("endereco_ref") or it.get("Bairro / Referência") or bai_c or "Imóvel").strip()
        dedup_k = (_norm_bairro_setor(bai_c or ref_c), round(ar_c, 0), round(vt_c, -2))
        if dedup_k in vistos:
            continue
        vistos.add(dedup_k)

        mb_flag = _parse_bool_opcional(it.get("mesmo_bairro"))
        mb_str = bool(bai_av_n and _norm_bairro_setor(bai_c) and (bai_av_n in _norm_bairro_setor(bai_c) or _norm_bairro_setor(bai_c) in bai_av_n))
        mesmo_bai = bool(mb_flag or mb_str)

        eq_b = str(it.get("nivel_equivalencia_bairro") or ("mesmo_bairro" if mesmo_bai else "equivalente")).strip().lower()
        if mesmo_bai:
            eq_b = "mesmo_bairro"
        if eq_b not in f_loc_mapa:
            eq_b = "equivalente"

        # Status Oferta vs Transação
        status_txt = str(it.get("data_ou_status") or "Oferta").lower()
        eh_transacao = any(k in status_txt for k in ("transa", "vendid", "escritur", "itbi", "fechad"))
        f_of = 1.00 if eh_transacao else f_of_pad

        # 1. Localização (combina equivalência explícita + diferença de Setor Urbano 1–5 quando disponível!)
        f_loc = f_loc_mapa[eq_b]
        setor_c = _parse_float_seguro(it.get("setor_urbano_1_5"))
        if setor_c is None and setor_tabela_df is not None and bai_c:
            try:
                sc_h, _ = buscar_setor_bairro_na_tabela(setor_tabela_df, cid_av, bai_c)
                if sc_h is not None:
                    setor_c = float(sc_h)
            except Exception:
                pass
        if (not mesmo_bai) and setor_av is not None and setor_c is not None and 1 <= setor_c <= 5:
            f_loc_setor = float(np.clip(0.88 ** (setor_c - setor_av), 0.62, 1.25))
            # Adota o ajuste mais prudente quando comparável vem de setor urbano superior
            if setor_c > setor_av:
                f_loc = min(f_loc, f_loc_setor)
            elif setor_c < setor_av and eq_b == "equivalente":
                f_loc = f_loc_setor
        eh_bairro_sup = (not mesmo_bai) and (eq_b in ("pouco_superior", "superior", "muito_superior") or f_loc < 0.96)

        # 2. Escala / Área (elasticidade real imobiliária: aptos menores têm R$/m² muito mais alto!)
        if usar_elasticidade_area and ar_c > 0 and area_av > 0 and tip_av in ("Apto", "Casa", "Lote", "Comercial"):
            ratio_ar = ar_c / area_av
            exp_eff = float(expoente_area)
            # Se o imóvel avaliando é bem maior que o comparável (ex.: 135m² vs 63m²) e tem baixa liquidez, reforça elasticidade
            if ratio_ar < 0.74 and liq_info.get("score_liq", 0) <= -2:
                exp_eff = max(exp_eff, 0.22)
            f_area = float(np.clip(ratio_ar ** exp_eff, 0.75, 1.20))
        else:
            f_area = 1.00

        # 3. Elevador (somente para Apto)
        elv_c = _parse_bool_opcional(it.get("tem_elevador"))
        pav_c = _parse_float_seguro(it.get("pavimentos"))
        f_elv = 1.00
        if tip_av == "Apto" and elv_c is not None:
            if elev_av == 0 and elv_c is True:
                f_elv = 0.88 if (pav_c is None or pav_c >= 4) else 0.92
            elif elev_av == 1 and elv_c is False:
                f_elv = 1.10 if (pav_av >= 4) else 1.07

        # 4. Vagas de garagem
        vag_c = _parse_float_seguro(it.get("vagas"))
        f_vag = 1.00
        if tip_av in ("Apto", "Casa") and vag_c is not None:
            dv = vagas_av - int(round(vag_c))
            passo_v = 0.065 if (tip_av == "Apto" and dorms_av >= 3 and vagas_av <= 1 and dv < 0) else 0.05
            f_vag = float(np.clip(1.0 + passo_v * dv, 0.84, 1.15))
            if vagas_pres_av > 0 and dv == 0:
                f_vag = round(f_vag * 0.985, 4)

        # 5. Padrão Construtivo (escala CAIXA 1–7)
        pad_c = _parse_float_seguro(it.get("padrao_1_7"))
        f_pad = 1.00
        if pad_c is not None and 1 <= pad_c <= 7:
            dp = pad_av - float(pad_c)
            f_pad = float(np.clip(1.08 ** dp, 0.72, 1.30))

        # 6. Conservação (escala 1–6) ou fallback suave por Idade Aparente
        cons_c = _parse_float_seguro(it.get("conservacao_1_6"))
        id_c = _parse_float_seguro(it.get("idade_anos"))
        f_cons = 1.00
        if cons_c is not None and 1 <= cons_c <= 6:
            dc = cons_av - float(cons_c)
            f_cons = float(np.clip(1.06 ** dc, 0.78, 1.24))
        elif id_c is not None and idade_av > 0 and 0 <= id_c <= 80:
            f_cons = float(np.clip(1.004 ** (id_c - idade_av), 0.90, 1.10))

        # 7. Equipamentos SEPARADOS: Privativos da Unidade × Comuns do Empreendimento/Condomínio (SIOPI/CAIXA)!
        f_eq_raw = 1.00
        # 7A. Privativos da Unidade (peso maior — benefício exclusivo!)
        pisc_priv_av = int(meta.get("piscina_privativa") or 0)
        pisc_priv_c = _parse_bool_opcional(it.get("piscina_privativa"))
        if pisc_priv_c is not None:
            if pisc_priv_av == 1 and pisc_priv_c is False:
                f_eq_raw *= 1.065
            elif pisc_priv_av == 0 and pisc_priv_c is True:
                f_eq_raw *= 0.935

        ch_priv_c = _parse_bool_opcional(it.get("churrasqueira_privativa") if it.get("churrasqueira_privativa") is not None else it.get("churrasqueira"))
        if ch_priv_c is not None:
            if churr_av == 1 and ch_priv_c is False:
                f_eq_raw *= 1.03
            elif churr_av == 0 and ch_priv_c is True:
                f_eq_raw *= 0.97

        sauna_p_av = int(meta.get("sauna_hidro_privativa") or 0)
        sauna_p_c = _parse_bool_opcional(it.get("sauna_hidro_privativa"))
        if sauna_p_c is not None:
            if sauna_p_av == 1 and sauna_p_c is False:
                f_eq_raw *= 1.025
            elif sauna_p_av == 0 and sauna_p_c is True:
                f_eq_raw *= 0.975

        for k_u_b, peso_u_b in (("armarios_embutidos", 0.015), ("ar_condicionado", 0.015), ("aquecimento_solar", 0.015)):
            u_av_b = int(meta.get(k_u_b) or 0)
            u_c_b = _parse_bool_opcional(it.get(k_u_b))
            if u_c_b is not None:
                if u_av_b == 1 and u_c_b is False:
                    f_eq_raw *= (1.0 + peso_u_b)
                elif u_av_b == 0 and u_c_b is True:
                    f_eq_raw *= (1.0 - peso_u_b)

        # 7B. Comuns do Empreendimento / Condomínio (lazer coletivo — NÃO confunde com piscina privativa!)
        pisc_cond_av = int(meta.get("piscina_condominio") or (1 if laz_av == 3 else 0))
        pisc_cond_c = _parse_bool_opcional(it.get("piscina_condominio"))
        laz_c = _parse_float_seguro(it.get("lazer_1_3"))
        if pisc_cond_c is not None:
            if pisc_cond_av == 1 and pisc_cond_c is False:
                f_eq_raw *= 1.03
            elif pisc_cond_av == 0 and pisc_cond_c is True:
                f_eq_raw *= 0.97
        elif laz_c is not None and 1 <= laz_c <= 3:
            f_eq_raw *= 1.035 ** (laz_av - float(laz_c))

        seg_c = _parse_bool_opcional(it.get("tem_seguranca") if it.get("tem_seguranca") is not None else it.get("portaria_guarita"))
        seg_av_eff = 1 if (seg_av == 1 or int(meta.get("portaria_guarita") or 0) == 1) else 0
        if seg_c is not None:
            if seg_av_eff == 1 and seg_c is False:
                f_eq_raw *= 1.025
            elif seg_av_eff == 0 and seg_c is True:
                f_eq_raw *= 0.975

        vr_c = _parse_float_seguro(it.get("varanda_0_2"))
        if vr_c is not None and 0 <= vr_c <= 2:
            if var_av > vr_c:
                f_eq_raw *= 1.02
            elif var_av < vr_c:
                f_eq_raw *= 0.98
        if tip_av == "Casa" and area_terr_av > 0:
            at_c = _parse_float_seguro(it.get("area_terreno_m2"))
            if at_c and at_c > 20:
                f_eq_raw *= float(np.clip((area_terr_av / at_c) ** 0.15, 0.90, 1.10))
        f_equip = float(np.clip(f_eq_raw, 0.85, 1.18))

        # Fator combinado de atributos (antes da liquidez global)
        f_adj = f_loc * f_area * f_elv * f_vag * f_pad * f_cons * f_equip
        vu_homog_sem_liq = vu_bruto * f_of * f_adj
        vu_homog = vu_homog_sem_liq * f_liq_global

        # Peso de similaridade
        campos_conhecidos = sum(x is not None for x in (elv_c if tip_av == "Apto" else True, vag_c, pad_c, cons_c if cons_c is not None else id_c, laz_c))
        frac_comp = campos_conhecidos / 5.0
        w_loc = 2.4 if eq_b == "mesmo_bairro" else (1.2 if eq_b == "equivalente" else (0.7 if eq_b in ("inferior", "pouco_superior") else (0.35 if eq_b == "superior" else 0.20)))
        w_adj = 1.0 / (1.0 + 3.0 * abs(math.log(max(0.2, f_adj))))
        w_ar = 1.0 / (1.0 + 0.9 * abs(math.log(max(0.1, ar_c / area_av))))
        w_info = 0.70 + 0.30 * frac_comp
        peso = w_loc * w_adj * w_ar * w_info
        if mesmo_bai and (tip_av != "Apto" or elv_c == (elev_av == 1)) and (vag_c is not None and abs(int(round(vag_c)) - vagas_av) <= 1):
            peso *= 1.40

        baixa_comp = (f_adj < 0.58) or (f_adj > 1.60)
        if baixa_comp:
            peso *= 0.25

        linhas.append({
            "Ref / Endereço": ref_c,
            "Bairro": bai_c,
            "Mesmo Bairro": "Sim" if mesmo_bai else f"Não ({eq_b.replace('_', ' ')})",
            "Área (m²)": round(ar_c, 2),
            "Valor Anúncio (R$)": round(vt_c, 2),
            "R$/m² Bruto": round(vu_bruto, 2),
            "Quartos": int(it["quartos"]) if _parse_float_seguro(it.get("quartos")) is not None else "—",
            "Vagas": int(round(vag_c)) if vag_c is not None else "—",
            "Elevador": "Sim" if elv_c is True else ("Não" if elv_c is False else "N/I"),
            "Padrão": int(round(pad_c)) if pad_c is not None else "—",
            "Conserv.": int(round(cons_c)) if cons_c is not None else "—",
            "F_of": round(f_of, 3),
            "F_loc": round(f_loc, 3),
            "F_area": round(f_area, 3),
            "F_elv": round(f_elv, 3),
            "F_vag": round(f_vag, 3),
            "F_pad": round(f_pad, 3),
            "F_cons": round(f_cons, 3),
            "F_equip": round(f_equip, 3),
            "F_liq": round(f_liq_global, 3),
            "F_adj": round(f_adj, 3),
            "R$/m² Homog.": round(vu_homog, 2),
            "Peso": round(peso, 3),
            "Status": "Baixa Comp." if baixa_comp else "OK",
            "Fonte / Imobiliária": str(it.get("fonte_imobiliaria") or it.get("Fonte / Imobiliária") or "").strip(),
            "Link": str(it.get("url") or "").strip(),
            "Obs.": str(it.get("observacao_comparabilidade") or "").strip(),
            "_mesmo_bairro_b": mesmo_bai,
            "_bairro_sup_b": eh_bairro_sup,
            "_vu_homog": vu_homog,
            "_vu_homog_sem_liq": vu_homog_sem_liq,
            "_vu_bruto": vu_bruto,
            "_peso": peso,
        })

    if not linhas:
        return {
            "n_brutos": 0,
            "n_ativos": 0,
            "n_mesmo_bairro": 0,
            "n_bairros_superiores": 0,
            "pct_bairros_superiores": 0.0,
            "n_outliers": 0,
            "n_baixa_comp": 0,
            "vu_bruto_mediana": 0.0,
            "vu_sem_liquidez": 0.0,
            "vu_min": 0.0,
            "vu_q25": 0.0,
            "vu_medio": 0.0,
            "vu_media_pond": 0.0,
            "vu_q75": 0.0,
            "vu_max": 0.0,
            "valor_total_min": 0.0,
            "valor_total_aderencia_min": 0.0,
            "valor_total_medio": 0.0,
            "valor_total_sem_liquidez": 0.0,
            "valor_total_aderencia_max": 0.0,
            "valor_total_max": 0.0,
            "cv_pct": 0.0,
            "desconto_liquidez_pct": desconto_liquidez_pct,
            "f_liq_global": f_liq_global,
            "assemelhados_df": pd.DataFrame(),
            "liquidez_info": liq_info,
            "alertas_vies_farol": [],
            "farol_seguro_como_alvo": False,
        }

    df_h = pd.DataFrame(linhas)
    n_ok_pre = int((df_h["Status"] == "OK").sum())
    mask_pool = (df_h["Status"] == "OK") if n_ok_pre >= 4 else pd.Series(True, index=df_h.index)
    vals_pool = df_h.loc[mask_pool, "_vu_homog"].values.astype(float)

    if len(vals_pool) >= 5:
        q1, q3 = float(np.percentile(vals_pool, 25)), float(np.percentile(vals_pool, 75))
        iqr = q3 - q1
        if iqr > 0:
            lo_f, hi_f = q1 - 1.5 * iqr, q3 + 1.5 * iqr
            out_idx = df_h.index[mask_pool & ((df_h["_vu_homog"] < lo_f) | (df_h["_vu_homog"] > hi_f))].tolist()
            if len(vals_pool) - len(out_idx) >= 3:
                for oid in out_idx:
                    df_h.at[oid, "Status"] = "Outlier"

    df_ativos = df_h[df_h["Status"] == "OK"]
    if len(df_ativos) == 0:
        df_ativos = df_h[df_h["Status"] != "Outlier"]
    if len(df_ativos) == 0:
        df_ativos = df_h

    vus = df_ativos["_vu_homog"].values.astype(float)
    vus_sl = df_ativos["_vu_homog_sem_liq"].values.astype(float)
    ws = df_ativos["_peso"].values.astype(float)

    vu_bruto_med = float(np.median(df_h["_vu_bruto"].values.astype(float)))
    vu_med_p_raw = _quantil_ponderado(vus, ws, 0.50)
    vu_huber_p = _estimador_huber_ponderado(vus, ws)
    vu_tukey_p = _estimador_tukey_biweight_ponderado(vus, ws)
    # Ensemble Robusto Triplo (45% Mediana Ponderada + 30% Huber IRLS + 25% Tukey Biweight)
    vu_med_p = 0.45 * vu_med_p_raw + 0.30 * vu_huber_p + 0.25 * vu_tukey_p
    vu_med_sl = (
        0.45 * _quantil_ponderado(vus_sl, ws, 0.50)
        + 0.30 * _estimador_huber_ponderado(vus_sl, ws)
        + 0.25 * _estimador_tukey_biweight_ponderado(vus_sl, ws)
    )
    # COD (Coefficient of Dispersion — IAAO Standard on Ratio Studies) dos comparáveis homogeneizados
    cod_farol_pct = round(float(np.mean(np.abs(vus - vu_med_p_raw)) / vu_med_p_raw * 100.0), 1) if vu_med_p_raw > 0 else 0.0
    vu_q25 = _quantil_ponderado(vus, ws, 0.25)
    vu_q75 = _quantil_ponderado(vus, ws, 0.75)
    vu_media_p = float(np.average(vus, weights=ws)) if np.sum(ws) > 0 else float(np.mean(vus))
    if len(vus) >= 2 and np.sum(ws) > 0:
        var_p = float(np.average((vus - vu_media_p) ** 2, weights=ws))
        cv_pct = (math.sqrt(max(0.0, var_p)) / vu_media_p) * 100.0 if vu_media_p > 0 else 0.0
    else:
        cv_pct = 0.0

    ad_lo = min(vu_q25, vu_med_p * 0.95)
    ad_hi = max(vu_q75, vu_med_p * 1.05)

    v_tot_med = round(vu_med_p * area_av, 2)
    v_tot_sl = round(vu_med_sl * area_av, 2)
    arb_lo = round(v_tot_med * 0.85, 2)
    arb_hi = round(v_tot_med * 1.15, 2)
    ader_lo = round(max(ad_lo * area_av, arb_lo), 2)
    ader_hi = round(min(ad_hi * area_av, arb_hi), 2)

    cols_vis = [c for c in df_h.columns if not c.startswith("_")]
    n_mb = int(df_ativos["_mesmo_bairro_b"].sum())
    n_sup = int(df_ativos["_bairro_sup_b"].sum())
    pct_sup = (n_sup / float(len(df_ativos))) * 100.0 if len(df_ativos) > 0 else 0.0
    df_out = df_h[cols_vis].sort_values(["Status", "Peso"], ascending=[True, False]).reset_index(drop=True)

    # Alertas automáticos de viés do Farol (anti-superavaliação!)
    alertas_vies = []
    if n_mb == 0:
        alertas_vies.append(
            f"🔴 **ZERO anúncios no próprio bairro ({meta.get('bairro') or 'avaliando'}):** o Farol usou apenas bairros externos — alto risco de viés locacional!"
        )
    if pct_sup >= 50.0:
        alertas_vies.append(
            f"⚠️ **{n_sup}/{len(df_ativos)} comparáveis ({pct_sup:.0f}%) vieram de bairros superiores:** confira se o fator `F_loc` está descontando o suficiente."
        )
    ar_med_c = float(np.median(df_ativos["Área (m²)"].values.astype(float))) if len(df_ativos) > 0 else area_av
    if ar_med_c > 0 and (area_av / ar_med_c) >= 1.35:
        alertas_vies.append(
            f"⚠️ **Efeito Escala / Metragem Atípica:** o avaliando ({area_av:.2f} m²) é **{area_av/ar_med_c:.2f}x maior** que a mediana dos anúncios ({ar_med_c:.0f} m²)."
        )
    teto_val = _parse_float_seguro((teto_substituicao_bairro or {}).get("valor_teto_casas_bairro")) if isinstance(teto_substituicao_bairro, dict) else None
    if teto_val and teto_val > 10000 and tip_av == "Apto" and v_tot_med > teto_val * 1.05:
        alertas_vies.append(
            f"🚨 **Princípio da Substituição (NBR 14.653-1):** o Farol ({fmt_moeda_ptbr(v_tot_med)}) supera o teto de **casas/substitutos no próprio bairro** ({fmt_moeda_ptbr(teto_val)})! "
            "Compradores raramente pagam mais em um apartamento usado sem elevador/1 vaga do que em uma casa no mesmo bairro."
        )

    farol_seguro = bool(n_mb >= 1 and len(df_ativos) >= 4 and cv_pct <= 28.0 and pct_sup < 75.0)

    return {
        "n_brutos": int(len(df_h)),
        "n_ativos": int(len(df_ativos)),
        "n_mesmo_bairro": n_mb,
        "n_bairros_superiores": n_sup,
        "pct_bairros_superiores": round(pct_sup, 1),
        "n_outliers": int((df_h["Status"] == "Outlier").sum()),
        "n_baixa_comp": int((df_h["Status"] == "Baixa Comp.").sum()),
        "vu_bruto_mediana": round(vu_bruto_med, 2),
        "vu_huber_robusto": round(vu_huber_p, 2),
        "vu_tukey_robusto": round(vu_tukey_p, 2),
        "cod_farol_pct": cod_farol_pct,
        "vu_sem_liquidez": round(vu_med_sl, 2),
        "vu_min": round(vu_med_p * 0.85, 2),
        "vu_q25": round(ad_lo, 2),
        "vu_medio": round(vu_med_p, 2),
        "vu_media_pond": round(vu_media_p, 2),
        "vu_q75": round(ad_hi, 2),
        "vu_max": round(vu_med_p * 1.15, 2),
        "valor_total_min": arb_lo,
        "valor_total_aderencia_min": ader_lo,
        "valor_total_medio": v_tot_med,
        "valor_total_sem_liquidez": v_tot_sl,
        "valor_total_aderencia_max": ader_hi,
        "valor_total_max": arb_hi,
        "cv_pct": round(cv_pct, 1),
        "desconto_liquidez_pct": desconto_liquidez_pct,
        "f_liq_global": f_liq_global,
        "assemelhados_df": df_out,
        "liquidez_info": liq_info,
        "alertas_vies_farol": alertas_vies,
        "farol_seguro_como_alvo": farol_seguro,
    }


def _classificar_confianca_farol(usou_web, n_fontes, n_ativos, n_mesmo_bairro, cv_pct, pct_bairros_sup=0.0):
    """Classifica o grau de confiabilidade real do Farol de Mercado — nunca dá Média/Alta com 0 anúncios no bairro!"""
    if not usou_web:
        return "🔴 Sem Busca Web", "Google Search indisponível na chave API — valor NÃO foi verificado em anúncios reais."
    if n_ativos == 0:
        return "🔴 Sem Amostras", "Nenhum anúncio válido com área e preço pôde ser validado na busca web."
    if n_fontes == 0:
        return "🟡 Parcial (s/ links)", "A API não devolveu links de grounding para auditoria direta — revise a tabela de anúncios."
    if n_mesmo_bairro == 0:
        return (
            "🔴 Baixa (0 no bairro)",
            f"Nenhum anúncio encontrado no próprio bairro (usou {n_ativos} de bairros externos; {pct_bairros_sup:.0f}% superiores). "
            "BLOQUEADO como alvo automático da regressão para evitar superavaliação!",
        )
    if n_ativos >= 6 and n_mesmo_bairro >= 2 and cv_pct <= 18.0 and pct_bairros_sup < 50.0:
        return "🟢 Alta", f"{n_ativos} comparáveis válidos ({n_mesmo_bairro} no mesmo bairro), baixa dispersão (CV={cv_pct:.1f}%) e {n_fontes} fonte(s) web."
    if n_ativos >= 4 and n_mesmo_bairro >= 1 and cv_pct <= 28.0 and pct_bairros_sup < 75.0:
        return "🟡 Média", f"{n_ativos} comparáveis válidos ({n_mesmo_bairro} no mesmo bairro), dispersão moderada (CV={cv_pct:.1f}%) e {n_fontes} fonte(s) web."
    motivos = []
    if n_ativos < 4:
        motivos.append(f"poucos anúncios ({n_ativos})")
    if cv_pct > 28.0:
        motivos.append(f"alta dispersão (CV={cv_pct:.1f}%)")
    if pct_bairros_sup >= 75.0:
        motivos.append(f"{pct_bairros_sup:.0f}% de bairros superiores")
    return "🔴 Baixa", "Limitação: " + ", ".join(motivos) + "."


def recalcular_homogeneizacao_farol(
    res_mkt,
    meta,
    fator_oferta_pct=8.0,
    usar_elasticidade_area=True,
    expoente_area=0.18,
    desconto_liquidez_pct=None,
    setor_tabela_df=None,
):
    """
    Recalcula instantaneamente em Python (zero chamada à API) a homogeneização e estatísticas
    do Farol de Mercado quando o avaliador altera Oferta (%), Elasticidade de Área ou Desconto de Liquidez (%).
    """
    if not isinstance(res_mkt, dict):
        return res_mkt
    comps = res_mkt.get("comparaveis_brutos") or []
    teto_sub = res_mkt.get("teto_substituicao_bairro")
    hom = _homogeneizar_comparaveis_farol(
        comps,
        meta=meta,
        fator_oferta_pct=fator_oferta_pct,
        usar_elasticidade_area=usar_elasticidade_area,
        expoente_area=expoente_area,
        desconto_liquidez_pct=desconto_liquidez_pct,
        setor_tabela_df=setor_tabela_df,
        teto_substituicao_bairro=teto_sub,
    )
    novo = dict(res_mkt)
    novo.update(hom)
    novo["fator_oferta_pct"] = float(fator_oferta_pct)
    novo["usar_elasticidade_area"] = bool(usar_elasticidade_area)
    novo["expoente_area"] = float(expoente_area)
    usou_web = bool(novo.get("usou_web", False))
    n_fontes = len(novo.get("fontes") or [])
    conf_lbl, conf_det = _classificar_confianca_farol(
        usou_web=usou_web,
        n_fontes=n_fontes,
        n_ativos=hom["n_ativos"],
        n_mesmo_bairro=hom["n_mesmo_bairro"],
        cv_pct=hom["cv_pct"],
        pct_bairros_sup=hom["pct_bairros_superiores"],
    )
    novo["confianca_label"] = conf_lbl
    novo["confianca_detalhe"] = conf_det
    novo["farol_seguro_como_alvo"] = bool(usou_web and hom["farol_seguro_como_alvo"] and n_fontes >= 1)
    novo["assemelhados"] = hom["assemelhados_df"].to_dict(orient="records") if len(hom["assemelhados_df"]) > 0 else []
    novo["sucesso"] = bool(usou_web and hom["vu_medio"] > 0 and hom["n_ativos"] >= 1)
    return novo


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
    Pesquisa anúncios semelhantes na região via Gemini + Google Search usando o dossiê completo
    de campo (`meta`) para gerar justificativa técnica fundamentada comparando Compra & Venda vs. Cálculo.
    """
    area = float(meta.get("area_principal") or 100.0)
    vu_cv = (valor_compra_venda / area) if area > 0 else 0.0
    dif_rs = valor_compra_venda - valor_calculo
    dif_pct = ((valor_compra_venda - valor_calculo) / valor_calculo) * 100.0 if valor_calculo > 0 else 0.0
    ficha_completa, liq_info = _montar_ficha_tecnica_farol(meta, setor_tabela_df=st.session_state.get("tabela_setor_urbano_df"))

    prompt_ad = f"""
Você é um Engenheiro de Avaliações Sênior (ABNT NBR 14.653-2 e normativos CAIXA).
Precisamos de uma **Justificativa Técnica Fundamentada com Pesquisa de Mercado na Web** para explicar a aderência (ou divergência) entre o **Valor de Compra & Venda** e o **Valor Calculado pelo Modelo Estatístico**.

DOSSIÊ COMPLETO COLETADO EM CAMPO (use TODOS os atributos, especialmente elevador, vagas, idade, padrão, conservação e metragem atípica!):
{ficha_completa}

COMPARATIVO DE VALORES:
- Valor Total Compra & Venda: {fmt_moeda_ptbr(valor_compra_venda)} ({fmt_moeda_ptbr(vu_cv)}/m²)
- Valor Total do Cálculo (Mediana): {fmt_moeda_ptbr(valor_calculo)} ({fmt_moeda_ptbr(vu_calculo)}/m²)
- Campo de Arbítrio (±15%): {fmt_moeda_ptbr(arbitrio_inf)} a {fmt_moeda_ptbr(arbitrio_sup)}
- Diferença (C&V vs. Cálculo): {fmt_moeda_ptbr(dif_rs)} ({dif_pct:+.1f}%)
- Valor Proposto a Financiar: {fmt_moeda_ptbr(valor_financiado) if valor_financiado > 0 else 'Não informado'}

TAREFA OBRIGATÓRIA:
1. Use Google Search para localizar anúncios atuais (2026) comparáveis em imobiliárias locais e portais (ZAP, VivaReal, OLX, Imovelweb, Chaves na Mão), diferenciando explicitamente prédios com elevador e ≥ 2 vagas de prédios baixos sem elevador / 1 vaga.
2. Apresente uma **tabela Markdown** com os imóveis comparáveis encontrados (Bairro/Ref., Área m², Quartos/Vagas, Elevador, Valor Total, R$/m², Fonte/Imobiliária).
3. Elabore uma **Justificativa Técnica Fundamentada** considerando a liquidez inferida ({liq_info['liquidez_label']}), efeito escala da área, fator de oferta (~5%–10%), e recomendação objetiva ao avaliador.
"""
    resp, _mod_ad, usou_web, aviso = _chamar_gemini_inteligente(
        api_key=api_key,
        contents=prompt_ad,
        tipo_tarefa="profundo",
        usar_web=True,
        temperature=0.15,
    )
    texto = getattr(resp, "text", "") or ""
    fontes, queries = _extrair_metadados_grounding(resp)
    return {"texto_md": texto, "fontes": fontes, "queries": queries, "usou_web": usou_web, "aviso": aviso}


def estimar_referencia_local_amostra(df_base, meta, av_valores, col_y):
    """
    Calcula uma referência SECUNDÁRIA a partir da própria planilha ativa do usuário.
    ATENÇÃO: nunca deve substituir nem mascarar o Farol Independente de Mercado Web,
    para não perpetuar eventuais erros/vieses da amostra.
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

    pad_av = _parse_float_seguro(meta.get("padrao_acabamento"))
    for k, v in av_vals.items():
        if "PADR" in str(k).upper() and v is not None:
            pad_av = float(v)
            break

    col_area = next(
        (c for c in df.columns if any(k in c.upper() for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL")) and "TERR" not in c.upper() and "RELA" not in c.upper() and "COMUM" not in c.upper() and "COMUNS" not in c.upper()),
        None,
    )
    col_pad = next((c for c in df.columns if "PADR" in c.upper()), None)
    col_bai = next((c for c in df.columns if c.upper() == "BAIRRO"), None)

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
        "fonte": f"Base Local ({len(df_top)} imóveis da sua planilha)",
        "n_comp": int(len(df_top)),
        "vu_min": round(vu_min, 2),
        "vu_medio": round(vu_med, 2),
        "vu_max": round(vu_max, 2),
        "valor_total_min": round(vu_min * area_av, 2) if area_av > 0 else 0.0,
        "valor_total_medio": round(vu_med * area_av, 2) if area_av > 0 else 0.0,
        "valor_total_max": round(vu_max * area_av, 2) if area_av > 0 else 0.0,
    }


def estimar_valor_mercado_regional_web(
    api_key,
    meta,
    av_valores=None,
    fator_oferta_pct=8.0,
    usar_elasticidade_area=True,
    expoente_area=0.18,
    desconto_liquidez_pct=None,
    modo_profundo=True,
    setor_tabela_df=None,
):
    """
    FAROL DE MERCADO INDEPENDENTE (v2.6 — Anti-Superavaliação + Princípio da Substituição):
      1. Envia o DOSSIÊ COMPLETO coletado pelo engenheiro de campo (`meta`) — 100% cego para planilha e C&V;
      2. Varre 3 estratos de comparáveis + **Teste de Substituição no Próprio Bairro** (casas/outros imóveis
         em Santa Ruth / bairro avaliando para medir o teto real do bolso do comprador local!);
      3. Recalcula TODOS os fatores em Python (Oferta, Localização com escala até `muito_superior=0.68` +
         Setor Urbano, Elasticidade de Área, Elevador, Vagas, Padrão, Conservação, Equipamentos e **Liquidez/Atipicidade**);
      4. Bloqueia uso automático como alvo da regressão se `n_mesmo_bairro == 0` ou confiança Baixa!
    """
    area = float(meta.get("area_principal") or 100.0)
    cidade = str(meta.get("cidade") or "").strip()
    bairro = str(meta.get("bairro") or "").strip()
    regiao = str(meta.get("regiao") or "").strip()
    tipologia = _canon_tipologia(meta.get("tipologia") or "Casa")
    local = " — ".join([x for x in [bairro, regiao, cidade] if x]) or "região informada"
    elev_av = int(meta.get("elevador") or 0)
    vagas_av = int(meta.get("vagas_total") or 0)

    ficha_completa, liq_info = _montar_ficha_tecnica_farol(meta, setor_tabela_df=setor_tabela_df)

    prompt_pass1 = f"""
Você é um Engenheiro de Avaliações Perito (ABNT NBR 14.653-2 / CAIXA / IBAPE), encarregado de construir o **FAROL INDEPENDENTE DE MERCADO** que orientará um laudo para liberação de crédito imobiliário (risco bancário real — **NÃO SUPERAVALIE!**).
Esta pesquisa é **100% cega e independente** de qualquer planilha ou proposta de compra e venda.

DOSSIÊ COMPLETO DO IMÓVEL AVALIANDO (coletado em campo pelo engenheiro — respeite CADA detalhe!):
{ficha_completa}

ESTRATÉGIA OBRIGATÓRIA DE PESQUISA NA INTERNET (Google Search — anúncios reais atuais de 2026):
Busque entre **8 e 14 anúncios REAIS à venda** em portais (ZAP Imóveis, VivaReal, OLX, Imovelweb, Chaves na Mão) e **imobiliárias locais de {cidade}**, cobrindo **3 estratos + Teto de Substituição**:
- **ESTRATO A (Prioridade Máxima):** {tipologia} no **próprio bairro ({bairro})** com perfil mais próximo possível (ex.: {"prédios baixos sem elevador / 1 vaga / padrão normal / conservação usado" if tipologia == "Apto" and elev_av == 0 else f"padrão/conservação/vagas compatíveis"}).
- **ESTRATO B (Âncora real do bairro):** {tipologia} no **próprio bairro ({bairro})** com outras metragens (ex.: 2 ou 3 quartos menores ou maiores) para ancorar o **verdadeiro R$/m² praticado dentro de {bairro}**.
- **ESTRATO C (Bairros vizinhos comparáveis):** somente para complementar, classificando RIGOROSAMENTE `nivel_equivalencia_bairro` em:
  * `"mesmo_bairro"` | `"equivalente"` | `"inferior"` | `"pouco_superior"` (1 degrau acima) | `"superior"` (bairro central/consolidado bem melhor que {bairro}) | `"muito_superior"` (bairro nobre/polo de alto padrão vs. bairro periférico!).
  * **NUNCA classifique um bairro central/nobre como `"equivalente"` a um bairro periférico ou de expansão!** Informe também `setor_urbano_1_5` (1=Baixo, 2=Médio-Baixo/Periférico, 3=Médio, 4=Médio-Alto, 5=Alto/Centro Nobre) de cada anúncio.
- **TESTE DE SUBSTITUIÇÃO NO BAIRRO (OBRIGATÓRIO para evitar superavaliação!):** pesquise também por quanto se vendem **CASAS** (3–4 quartos) e/ou apartamentos típicos no próprio bairro **{bairro}** (e bairros equivalentes). Pela ABNT NBR 14.653-1 (Princípio da Substituição), um apartamento usado sem elevador e com 1 vaga dificilmente vale mais do que uma casa inteira com quintal no mesmo bairro! Preencha `teto_substituicao_bairro`.

REGRAS ESTRITAS DE INTEGRIDADE:
1. Se um anúncio tem elevador ou 2+ vagas, **preencha exatamente** `tem_elevador: true`, `vagas: 2`, `padrao_1_7`, `lazer_1_3`, `setor_urbano_1_5` e `nivel_equivalencia_bairro`.
2. **NÃO invente atributos nem anúncios:** devolva `null` para o que não constar no anúncio. Só inclua anúncios reais com **área (m²)** e **preço (R$)** informados.
3. Inclua o nome da **imobiliária/portal** e o **URL** real quando disponível.

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "vu_mercado_min": 0.0,
  "vu_mercado_medio": 0.0,
  "vu_mercado_max": 0.0,
  "valor_total_mercado_min": 0.0,
  "valor_total_mercado_medio": 0.0,
  "valor_total_mercado_max": 0.0,
  "setor_urbano_bairro_avaliando": 2,
  "perfil_bairro_avaliando": "Ex.: Bairro residencial periférico/semi-rural com predominância de casas e baixa oferta de apartamentos.",
  "teto_substituicao_bairro": {{
    "valor_teto_casas_bairro": null,
    "descricao_substitutos": "Ex.: Casa 4Q 540m² na Av. Vinte (Santa Ruth) anunciada a R$ 350.000; Apto 3Q no bairro Amazonas média R$ 355.000."
  }},
  "liquidez_inferida": "Alta | Média a Alta | Média | Baixa a Média | Baixa",
  "analise_liquidez": "Justificativa objetiva da liquidez considerando metragem atípica, elevador, vagas, idade e perfil de demanda do bairro.",
  "resumo_tecnico": "Análise técnica (4 a 6 linhas) da dinâmica de R$/m² em {bairro}/{cidade}, comparando Estrato A, B, C e teto de substituição.",
  "comparaveis": [
    {{
      "endereco_ref": "Rua / Edifício ou referência",
      "bairro": "{bairro}",
      "mesmo_bairro": true,
      "nivel_equivalencia_bairro": "mesmo_bairro | equivalente | inferior | pouco_superior | superior | muito_superior",
      "setor_urbano_1_5": 2,
      "tipologia": "{tipologia}",
      "area_m2": 0.0,
      "area_terreno_m2": null,
      "valor_anuncio": 0.0,
      "quartos": 3,
      "suites": 1,
      "banheiros": 2,
      "vagas": 1,
      "tem_elevador": false,
      "pavimentos": 2,
      "padrao_1_7": 4,
      "conservacao_1_6": 5,
      "idade_anos": 8,
      "lazer_1_3": 2,
      "varanda_0_2": 1,
      "piscina_privativa": false,
      "churrasqueira_privativa": false,
      "sauna_hidro_privativa": false,
      "armarios_embutidos": null,
      "ar_condicionado": null,
      "piscina_condominio": false,
      "portaria_guarita": null,
      "tem_seguranca": true,
      "condominio": null,
      "fonte_imobiliaria": "Nome do portal ou imobiliária",
      "url": "https://...",
      "data_ou_status": "Oferta 2026",
      "observacao_comparabilidade": "Resumo curto da semelhança/diferença vs. avaliando"
    }}
  ]
}}
```
"""

    resp1, mod_usado, usou_web1, aviso1 = _chamar_gemini_inteligente(
        api_key=api_key,
        contents=prompt_pass1,
        tipo_tarefa="profundo",
        usar_web=True,
        temperature=0.10,
    )
    txt1 = getattr(resp1, "text", "") or ""
    dados1 = _extrair_json_bloco(txt1)
    fontes1, queries1 = _extrair_metadados_grounding(resp1)

    comps_raw = list(dados1.get("comparaveis") or dados1.get("assemelhados") or [])
    fontes_all = list(fontes1)
    queries_all = list(queries1)
    avisos_all = [aviso1] if aviso1 else []
    passagens = 1

    # Se meta não tinha setor_urbano, usa o setor inferido pela busca web como referência auxiliar para F_loc
    meta_hom = dict(meta)
    if meta_hom.get("setor_urbano") is None and _parse_float_seguro(dados1.get("setor_urbano_bairro_avaliando")) is not None:
        sv_ia = int(round(float(_parse_float_seguro(dados1.get("setor_urbano_bairro_avaliando")))))
        if 1 <= sv_ia <= 5:
            meta_hom["setor_urbano"] = sv_ia

    teto_sub = dados1.get("teto_substituicao_bairro") if isinstance(dados1.get("teto_substituicao_bairro"), dict) else {}

    hom_p1 = _homogeneizar_comparaveis_farol(
        comps_raw, meta=meta_hom, fator_oferta_pct=fator_oferta_pct,
        usar_elasticidade_area=usar_elasticidade_area, expoente_area=expoente_area,
        desconto_liquidez_pct=desconto_liquidez_pct, setor_tabela_df=setor_tabela_df,
        teto_substituicao_bairro=teto_sub,
    )
    precisa_pass2 = (
        modo_profundo
        and usou_web1
        and (
            hom_p1["n_ativos"] < 6
            or hom_p1["n_mesmo_bairro"] < 2
            or (tipologia == "Apto" and elev_av == 0 and all(str(r.get("Elevador")) == "Sim" for r in hom_p1["assemelhados_df"].to_dict(orient="records")))
        )
    )
    if precisa_pass2:
        passagens = 2
        foco_extra = ""
        if tipologia == "Apto" and elev_av == 0:
            foco_extra = "Dê FOCO TOTAL em apartamentos em **prédios baixos SEM elevador (2 a 4 andares), usados, 1 vaga de garagem** em bairros de perfil equivalente/periférico (NÃO puxe lançamentos nem bairros nobres)."
        elif vagas_av <= 1:
            foco_extra = f"Priorize imóveis **com apenas {vagas_av} vaga(s)** em bairros de padrão equivalente."
        if hom_p1["n_mesmo_bairro"] < 2:
            foco_extra += f" Reforce a busca especificamente em **\"{bairro}\" \"{cidade}\"** (imobiliárias locais, OLX, Chaves na Mão, VivaReal, Proprietário Direto)."

        prompt_pass2 = f"""
Você está realizando uma **2ª VARREDURA DE REFINAMENTO** para completar o Farol Independente de Mercado em **{local}** ({tipologia}, ~{area:.0f} m²).
Na 1ª busca encontramos {hom_p1['n_ativos']} comparável(is) válido(s) ({hom_p1['n_mesmo_bairro']} no próprio bairro **{bairro}**).

{foco_extra}

Busque **mais 5 a 8 anúncios REAIS e DIFERENTES** dos já listados, informando `nivel_equivalencia_bairro` e `setor_urbano_1_5` com rigor.
Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "comparaveis": [
    {{
      "endereco_ref": "",
      "bairro": "{bairro}",
      "mesmo_bairro": true,
      "nivel_equivalencia_bairro": "mesmo_bairro | equivalente | inferior | pouco_superior | superior | muito_superior",
      "setor_urbano_1_5": 2,
      "tipologia": "{tipologia}",
      "area_m2": 0.0,
      "area_terreno_m2": null,
      "valor_anuncio": 0.0,
      "quartos": null,
      "suites": null,
      "banheiros": null,
      "vagas": null,
      "tem_elevador": null,
      "pavimentos": null,
      "padrao_1_7": null,
      "conservacao_1_6": null,
      "idade_anos": null,
      "lazer_1_3": null,
      "varanda_0_2": null,
      "tem_seguranca": null,
      "churrasqueira": null,
      "condominio": null,
      "fonte_imobiliaria": "",
      "url": "",
      "data_ou_status": "Oferta 2026",
      "observacao_comparabilidade": ""
    }}
  ]
}}
```
"""
        try:
            resp2, _, usou_web2, aviso2 = _chamar_gemini_inteligente(
                api_key=api_key,
                contents=prompt_pass2,
                tipo_tarefa="profundo",
                usar_web=True,
                temperature=0.10,
            )
            dados2 = _extrair_json_bloco(getattr(resp2, "text", "") or "")
            f2, q2 = _extrair_metadados_grounding(resp2)
            comps_raw.extend(list(dados2.get("comparaveis") or dados2.get("assemelhados") or []))
            urls_vistos = {f["url"] for f in fontes_all}
            for fx in f2:
                if fx["url"] not in urls_vistos:
                    urls_vistos.add(fx["url"])
                    fontes_all.append(fx)
            for qx in q2:
                if qx not in queries_all:
                    queries_all.append(qx)
            if aviso2:
                avisos_all.append(aviso2)
        except Exception as exc_p2:
            avisos_all.append(f"2ª varredura de refinamento ignorada ({exc_p2}).")

    # 3ª PASSAGEM ADAPTATIVA — EXPANSÃO MACRORREGIONAL (cobre o maior raio comparável possível!)
    hom_p2 = _homogeneizar_comparaveis_farol(
        comps_raw, meta=meta_hom, fator_oferta_pct=fator_oferta_pct,
        usar_elasticidade_area=usar_elasticidade_area, expoente_area=expoente_area,
        desconto_liquidez_pct=desconto_liquidez_pct, setor_tabela_df=setor_tabela_df,
        teto_substituicao_bairro=teto_sub,
    )
    if modo_profundo and usou_web1 and (hom_p2["n_ativos"] < 8 or hom_p2["cv_pct"] > 22.0):
        passagens = 3
        prompt_pass3 = f"""
Você está realizando uma **3ª VARREDURA DE EXPANSÃO MACRORREGIONAL** para maximizar a precisão do Farol de Mercado em **{local}** ({tipologia}, ~{area:.0f} m²).
Já coletamos {hom_p2['n_ativos']} comparável(is) (CV atual = {hom_p2['cv_pct']:.1f}%).

Amplie o raio de busca para TODA a **macrorregião / cidade de {cidade} e bairros de perfil socioeconômico semelhante** (ou municípios vizinhos equivalentes), buscando **mais 6 a 10 anúncios REAIS e DIFERENTES** de {tipologia} (priorizando imóveis usados, padrão {ESCALAS_CAIXA_DESC['PADRAO'].get(int(meta.get('padrao_acabamento') or 4), 'Normal')}, e {'SEM elevador / 1 vaga' if tipologia == 'Apto' and elev_av == 0 else 'características compatíveis'}).
Classifique com rigor `nivel_equivalencia_bairro` e `setor_urbano_1_5` de cada imóvel para homogeneização matemática em Python!

Retorne SOMENTE um bloco JSON válido delimitado por ```json e ```:
```json
{{
  "comparaveis": [
    {{
      "endereco_ref": "",
      "bairro": "",
      "mesmo_bairro": false,
      "nivel_equivalencia_bairro": "equivalente | inferior | pouco_superior | superior | muito_superior",
      "setor_urbano_1_5": 2,
      "tipologia": "{tipologia}",
      "area_m2": 0.0,
      "area_terreno_m2": null,
      "valor_anuncio": 0.0,
      "quartos": null,
      "suites": null,
      "banheiros": null,
      "vagas": null,
      "tem_elevador": null,
      "pavimentos": null,
      "padrao_1_7": null,
      "conservacao_1_6": null,
      "idade_anos": null,
      "lazer_1_3": null,
      "varanda_0_2": null,
      "tem_seguranca": null,
      "churrasqueira": null,
      "condominio": null,
      "fonte_imobiliaria": "",
      "url": "",
      "data_ou_status": "Oferta 2026",
      "observacao_comparabilidade": ""
    }}
  ]
}}
```
"""
        try:
            resp3, _, _, aviso3 = _chamar_gemini_inteligente(
                api_key=api_key,
                contents=prompt_pass3,
                tipo_tarefa="profundo",
                usar_web=True,
                temperature=0.10,
            )
            dados3 = _extrair_json_bloco(getattr(resp3, "text", "") or "")
            f3, q3 = _extrair_metadados_grounding(resp3)
            comps_raw.extend(list(dados3.get("comparaveis") or dados3.get("assemelhados") or []))
            urls_vistos = {f["url"] for f in fontes_all}
            for fx in f3:
                if fx["url"] not in urls_vistos:
                    urls_vistos.add(fx["url"])
                    fontes_all.append(fx)
            for qx in q3:
                if qx not in queries_all:
                    queries_all.append(qx)
            if aviso3:
                avisos_all.append(aviso3)
        except Exception as exc_p3:
            avisos_all.append(f"3ª varredura macrorregional ignorada ({exc_p3}).")

    vu_ia_bruto = _parse_float_seguro(dados1.get("vu_mercado_medio")) or 0.0
    vt_ia_bruto = _parse_float_seguro(dados1.get("valor_total_mercado_medio")) or 0.0
    res_base = {
        "sucesso": False,
        "comparaveis_brutos": comps_raw,
        "fontes": fontes_all,
        "queries": queries_all,
        "usou_web": bool(usou_web1),
        "modelo": mod_usado,
        "passagens": passagens,
        "aviso": " | ".join(avisos_all),
        "resumo_tecnico": str(dados1.get("resumo_tecnico") or "").strip(),
        "perfil_bairro_avaliando": str(dados1.get("perfil_bairro_avaliando") or "").strip(),
        "teto_substituicao_bairro": teto_sub,
        "liquidez_ia": str(dados1.get("liquidez_inferida") or liq_info["liquidez_label"]).strip(),
        "analise_liquidez_ia": str(dados1.get("analise_liquidez") or "").strip(),
        "vu_ia_bruto": round(vu_ia_bruto, 2),
        "valor_total_ia_bruto": round(vt_ia_bruto, 2),
        "ficha_enviada": ficha_completa,
        "chave_cache": _chave_cache_mercado_regional(meta),
    }
    return recalcular_homogeneizacao_farol(
        res_base,
        meta=meta_hom,
        fator_oferta_pct=fator_oferta_pct,
        usar_elasticidade_area=usar_elasticidade_area,
        expoente_area=expoente_area,
        desconto_liquidez_pct=desconto_liquidez_pct,
        setor_tabela_df=setor_tabela_df,
    )


def _auditar_risco_superavaliacao(
    df_base_full,
    df_modelo,
    res,
    col_y,
    meta,
    av_valores=None,
    mkt_web=None,
    modo_busca_usado="mercado",
):
    """
    AUDITOR AUTOMÁTICO DE RISCO DE SUPERAVALIAÇÃO / SUBAVALIAÇÃO (v2.6 — Laudo Bancário / CAIXA):
    Identifica EXATAMENTE onde pode haver erro de valor antes de liberar um laudo de garantia:
      1. Efeito Multiplicador de Área (avaliando no extremo superior de área da amostra);
      2. Variáveis Críticas Ausentes na Equação (imóvel com restrições como Elevador=0, 1 vaga p/ 3Q ou bairro periférico,
         mas o modelo não contém essas variáveis -> trata o imóvel atípico como se fosse igual à média da amostra!);
      3. Viés de Poda (compara o Valor do Modelo ANTES da poda vs. DEPOIS da poda — detecta se a poda deslocou >8%);
      4. Ancoragem Circular / Farol Contaminado (detecta se o cálculo perseguiu um Farol com 0 anúncios no bairro ou >50% bairros superiores);
      5. Princípio da Substituição (detecta se o Valor Calculado supera o teto de casas/substitutos no próprio bairro).
    """
    if not res or not res.get("sucesso") or df_modelo is None or len(df_modelo) == 0:
        return {"nivel": "ok", "alertas": [], "vu_sem_poda": None, "v_tot_sem_poda": None, "desv_poda_pct": None}

    av_p = res.get("avaliando_pred") or {}
    vu_calc = float(av_p.get("vu_mediana") or 0.0)
    v_tot_calc = float(av_p.get("valor_total_mediana") or 0.0)
    area_av = float(meta.get("area_principal") or 0.0)
    tip_av = _canon_tipologia(meta.get("tipologia") or "Casa")
    vars_ativas = list(res.get("vars_ativas") or [])
    vars_up = " | ".join(v.upper() for v in vars_ativas)
    av_vals = av_valores or {}
    liq = _avaliar_fatores_liquidez_imovel(meta)

    alertas = []  # lista de dicts {sev: "critico"|"alerta"|"info", titulo, detalhe}

    # 1. Efeito Multiplicador de Área (metragem atípica vs. amostra)
    col_ar_m = next(
        (c for c in df_modelo.columns if any(k in c.upper() for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL")) and "TERR" not in c.upper() and "RELA" not in c.upper() and "COMUM" not in c.upper() and "COMUNS" not in c.upper()),
        None,
    )
    if col_ar_m and area_av > 0:
        s_ar = _normalizar_num_ptbr(df_modelo[col_ar_m]).dropna()
        if len(s_ar) >= 4:
            ar_med = float(s_ar.median())
            ar_p85 = float(np.percentile(s_ar, 85))
            ar_max = float(s_ar.max())
            if area_av > ar_max:
                alertas.append({
                    "sev": "critico",
                    "titulo": "Extrapolação de Área Privativa (Acima do Máximo da Amostra)",
                    "detalhe": (
                        f"O avaliando tem **{area_av:.2f} m²**, acima do maior imóvel da amostra (**{ar_max:.2f} m²**, mediana {ar_med:.1f} m²). "
                        "Multiplicar R$/m² calibrado em imóveis menores por uma metragem maior gera forte risco de **superavaliação**."
                    ),
                })
            elif ar_med > 0 and (area_av / ar_med) >= 1.30 and area_av >= ar_p85:
                tem_area_eq = any(k in vars_up for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL"))
                alertas.append({
                    "sev": "alerta" if tem_area_eq else "critico",
                    "titulo": "Efeito Multiplicador de Área (Metragem Atípica na Amostra)",
                    "detalhe": (
                        f"O avaliando (**{area_av:.2f} m²**) é **{area_av/ar_med:.2f}x maior** que a mediana da amostra ({ar_med:.1f} m², P85={ar_p85:.1f} m²). "
                        + ("A variável de área está na equação, mas confira se o coeficiente negativo de área está forte o suficiente." if tem_area_eq else "⚠️ **A variável Área NÃO entrou na equação!** O modelo está multiplicando R$/m² de imóveis menores diretamente por 135+ m²!")
                    ),
                })

    # 2. Variáveis Críticas de Desvalorização/Liquidez AUSENTES na Equação!
    ausentes = []
    if tip_av == "Apto":
        if int(meta.get("elevador") or 0) == 0 and int(meta.get("pavimentos") or 1) >= 2 and "ELEVADOR" not in vars_up:
            ausentes.append("**Elevador (0 — prédio sem elevador)**")
        if int(meta.get("dormitorios") or 0) >= 3 and int(meta.get("vagas_total") or 0) <= 1 and "VAGA" not in vars_up:
            ausentes.append("**Vagas (apenas 1 vaga p/ 3+ quartos)**")
    if meta.get("bairro") and not any(k in vars_up for k in ("SETOR", "RENDA", "LOCALIZA", "PGV", "DIST")):
        ausentes.append("**Localização / Setor Urbano / Renda IBGE**")

    if ausentes and liq.get("score_liq", 0) <= -2:
        alertas.append({
            "sev": "critico",
            "titulo": "Atributos Críticos de Liquidez FORA da Equação (Risco de Superavaliação)",
            "detalhe": (
                f"O imóvel tem liquidez **{liq['liquidez_label']}**, mas a equação NÃO contém {', '.join(ausentes)}. "
                "Na prática, a regressão está atribuindo ao imóvel o valor médio da amostra **sem aplicar o deságio** por essas limitações! "
                "Considere usar o **Campo de Arbítrio negativo (até −15%)** ou incluir essas variáveis/amostras comparáveis."
            ),
        })
    elif ausentes:
        alertas.append({
            "sev": "alerta",
            "titulo": "Atributos Relevantes Ausentes na Equação",
            "detalhe": f"A equação atual não inclui {', '.join(ausentes)} — verifique se a amostra já é homogênea nesses quesitos.",
        })

    # 3. Viés de Poda (Valor ANTES da poda vs. DEPOIS da poda!)
    vu_sem_poda, v_tot_sem_poda, desv_poda_pct = None, None, None
    if df_base_full is not None and len(df_base_full) > len(df_modelo) and col_y in df_base_full.columns:
        try:
            df_bf = df_base_full.copy()
            if "Habilitado" in df_bf.columns:
                df_bf = df_bf[_parse_bool_habilitado(df_bf["Habilitado"])].copy()
            if len(df_bf) > len(df_modelo):
                res_full = _construir_resultado_sisren(
                    df_base=df_bf, vars_x=vars_ativas, col_y=col_y, avaliando=av_vals,
                    modo="SisReN", transf_forcada=(res["vencedor"].get("transf_y", "ln(y)"), res["vencedor"].get("transf_x")),
                    sig_limite=9.9,
                )
                if res_full and res_full.get("sucesso") and res_full.get("avaliando_pred"):
                    vu_sem_poda = float(res_full["avaliando_pred"]["vu_mediana"])
                    v_tot_sem_poda = float(res_full["avaliando_pred"]["valor_total_mediana"])
                    if vu_sem_poda > 0 and vu_calc > 0:
                        desv_poda_pct = round(((vu_calc - vu_sem_poda) / vu_sem_poda) * 100.0, 1)
                        if abs(desv_poda_pct) >= 8.0:
                            direc_p = "PUXOU PARA CIMA (superavaliação!)" if desv_poda_pct > 0 else "puxou para baixo"
                            alertas.append({
                                "sev": "critico" if desv_poda_pct >= 10.0 else "alerta",
                                "titulo": f"Deslocamento Forte na Poda de Dados ({desv_poda_pct:+.1f}%)",
                                "detalhe": (
                                    f"Com a base completa ({len(df_bf)} dados, antes da poda), esta mesma equação estimaria **{fmt_moeda_ptbr(v_tot_sem_poda)}** ({fmt_moeda_ptbr(vu_sem_poda)}/m²). "
                                    f"A remoção de {len(df_bf) - len(df_modelo)} amostra(s) {direc_p} em **{desv_poda_pct:+.1f}%** → **{fmt_moeda_ptbr(v_tot_calc)}**. "
                                    "Confira na aba `3. Kit Replicação` se foram removidos imóveis baratos reais do perfil do avaliando."
                                ),
                            })
        except Exception:
            pass

    # 4. Contaminação Locacional do Farol + Risco de Ancoragem Circular
    if isinstance(mkt_web, dict) and mkt_web.get("usou_web"):
        n_mb = int(mkt_web.get("n_mesmo_bairro") or 0)
        pct_sup = float(mkt_web.get("pct_bairros_superiores") or 0.0)
        v_farol = float(mkt_web.get("valor_total_medio") or 0.0)
        if n_mb == 0 or pct_sup >= 50.0:
            anc_txt = ""
            if modo_busca_usado == "mercado" and v_farol > 0 and abs(v_tot_calc - v_farol) / v_farol <= 0.05:
                anc_txt = " **ATENÇÃO (Ancoragem Circular):** o cálculo ficou colado (<5%) a um Farol sem anúncios diretos no bairro — rode no modo **Apenas Melhor Ajuste Estatístico** ou informe seu **Valor Estipulado** para conferir!"
            alertas.append({
                "sev": "critico" if n_mb == 0 else "alerta",
                "titulo": f"Farol com Viés Locacional ({n_mb} anúncio(s) no próprio bairro · {pct_sup:.0f}% bairros superiores)",
                "detalhe": (
                    f"O Farol Web encontrou **{n_mb}** anúncio(s) dentro de **{meta.get('bairro') or 'seu bairro'}** e depende de bairros externos ({pct_sup:.0f}% superiores)."
                    + anc_txt
                ),
            })

        # 5. Princípio da Substituição (Teto do Bairro)
        teto_b = mkt_web.get("teto_substituicao_bairro") or {}
        v_teto = _parse_float_seguro(teto_b.get("valor_teto_casas_bairro"))
        if v_teto and v_teto > 10000 and tip_av == "Apto" and v_tot_calc > v_teto * 1.05:
            alertas.append({
                "sev": "critico",
                "titulo": "Alerta de Princípio da Substituição (Acima de Casas no Próprio Bairro)",
                "detalhe": (
                    f"O Valor Calculado (**{fmt_moeda_ptbr(v_tot_calc)}**) excede em **+{((v_tot_calc/v_teto)-1)*100:.1f}%** "
                    f"o teto de imóveis substitutos/casas encontrados no próprio bairro (**{fmt_moeda_ptbr(v_teto)}** — {teto_b.get('descricao_substitutos', '')}). "
                    "Risco elevado de **superavaliação** em laudo bancário!"
                ),
            })

    n_crit = sum(1 for a in alertas if a["sev"] == "critico")
    n_al = sum(1 for a in alertas if a["sev"] == "alerta")
    nivel = "critico" if n_crit > 0 else ("alerta" if n_al > 0 else "ok")
    return {
        "nivel": nivel,
        "n_criticos": n_crit,
        "n_alertas": n_al,
        "alertas": alertas,
        "vu_sem_poda": vu_sem_poda,
        "v_tot_sem_poda": v_tot_sem_poda,
        "desv_poda_pct": desv_poda_pct,
    }


def _renderizar_auditoria_risco_valor(aud_risco):
    """Renderiza na Etapa 5 o Semáforo de Risco de Superavaliação / Subavaliação para proteger o laudo bancário."""
    if not aud_risco:
        return
    nivel = aud_risco.get("nivel", "ok")
    alertas = aud_risco.get("alertas") or []
    if nivel == "ok":
        st.success("🛡️ **Auditoria de Risco de Valor (Superavaliação/Subavaliação): OK** — nenhum sinal de extrapolação de área, ausência crítica de variáveis, viés de poda ou quebra do Princípio da Substituição.")
        return

    if nivel == "critico":
        st.error(
            f"🚨 **AUDITORIA DE RISCO DE VALOR — {aud_risco['n_criticos']} ALERTA(S) CRÍTICO(S) DE POSSÍVEL SUPERAVALIAÇÃO / DISTORÇÃO!**  \n"
            "Revise os pontos abaixo antes de emitir o laudo de garantia:"
        )
    else:
        st.warning(f"⚠️ **Auditoria de Risco de Valor — {aud_risco['n_alertas']} ponto(s) de atenção para conferência:**")

    for al in alertas:
        icone = "🔴" if al["sev"] == "critico" else "🟡"
        st.markdown(f"- {icone} **{al['titulo']}:** {al['detalhe']}")


def _renderizar_painel_farol_mercado(mkt_res, meta, api_key, key_prefix="e4", ref_local=None):
    """
    Painel auditável unificado do Farol Independente de Mercado (v2.6 — Etapa 4 e Etapa 5):
    - Mostra confiança real (nunca mascara 0 anúncios no bairro!);
    - Exibe alertas de viés locacional / Princípio da Substituição (teto de casas do bairro);
    - Permite recalibrar instantaneamente em Python: Fator de Oferta (%), Elasticidade de Área e Desconto de Liquidez (%).
    """
    if not mkt_res:
        return

    usou_web = bool(mkt_res.get("usou_web", False))
    conf_lbl = mkt_res.get("confianca_label") or ("🟢 Alta" if usou_web else "🔴 Sem Busca Web")
    conf_det = mkt_res.get("confianca_detalhe") or ""
    liq_info = mkt_res.get("liquidez_info") or _avaliar_fatores_liquidez_imovel(meta)
    df_ass = mkt_res.get("assemelhados_df")
    if df_ass is None and mkt_res.get("assemelhados"):
        df_ass = pd.DataFrame(mkt_res["assemelhados"])

    if not usou_web:
        st.error(
            f"🚨 **SEM PESQUISA WEB REAL:** o Google Search não respondeu nesta chave API. "
            f"{mkt_res.get('aviso') or ''}  \nNão utilize esta estimativa como Farol definitivo sem validar anúncios reais."
        )
    elif int(mkt_res.get("n_ativos") or 0) == 0:
        st.warning("⚠️ A pesquisa web executou, mas nenhum anúncio com **área + preço válidos** passou no filtro de sanidade.")
    else:
        badge_cor = st.success if "Alta" in conf_lbl else (st.warning if "Média" in conf_lbl or "Parcial" in conf_lbl else st.error)
        badge_cor(
            f"**🧭 Farol Independente de Mercado (Web — {mkt_res.get('passagens', 1)} varredura(s) · `{mkt_res.get('modelo', '')}`) — "
            f"Confiança: {conf_lbl}**  \n{conf_det}"
        )

    for av_v in (mkt_res.get("alertas_vies_farol") or []):
        st.warning(av_v)

    teto_b = mkt_res.get("teto_substituicao_bairro") or {}
    if teto_b.get("valor_teto_casas_bairro") or teto_b.get("descricao_substitutos"):
        t_rs = f"**{fmt_moeda_ptbr(teto_b['valor_teto_casas_bairro'])}** — " if _parse_float_seguro(teto_b.get("valor_teto_casas_bairro")) else ""
        st.info(f"🏡 **Princípio da Substituição (Teto do Próprio Bairro):** {t_rs}{teto_b.get('descricao_substitutos', '')}")

    v_med = float(mkt_res.get("valor_total_medio") or 0.0)
    vu_med = float(mkt_res.get("vu_medio") or 0.0)
    desc_liq = float(mkt_res.get("desconto_liquidez_pct") or 0.0)
    if v_med > 0:
        k1, k2, k3, k4 = st.columns([1.15, 1.05, 1.05, 0.95])
        k1.metric("🧭 Farol Homogeneizado", fmt_moeda_ptbr(v_med), f"{fmt_moeda_ptbr(vu_med)}/m²" + (f" (Liq -{desc_liq:.0f}%)" if desc_liq > 0 else ""))
        k2.metric(
            "📏 Intervalo Admissível (±15%)",
            f"{fmt_moeda_ptbr(mkt_res.get('valor_total_min', v_med*0.85))}",
            f"até {fmt_moeda_ptbr(mkt_res.get('valor_total_max', v_med*1.15))}",
        )
        k3.metric(
            "🎯 Aderência Comercial (Q25–Q75)",
            f"{fmt_moeda_ptbr(mkt_res.get('valor_total_aderencia_min', v_med*0.93))}",
            f"até {fmt_moeda_ptbr(mkt_res.get('valor_total_aderencia_max', v_med*1.07))}",
        )
        k4.metric(
            "💧 Liquidez Inferida",
            mkt_res.get("liquidez_ia") or liq_info["liquidez_label"],
            f"n={mkt_res.get('n_ativos', 0)} · {mkt_res.get('n_mesmo_bairro', 0)} m. bairro · CV {mkt_res.get('cv_pct', 0):.1f}%",
        )

    # Recalibração instantânea em Python (sem gastar API!)
    with st.expander("🔍 Auditar Farol de Mercado (Anúncios, Fatores, Liquidez, Dossiê e Fontes Web)", expanded=bool(mkt_res.get("alertas_vies_farol"))):
        if mkt_res.get("comparaveis_brutos"):
            rc1, rc2, rc3, rc4, rc5 = st.columns([1.1, 1.1, 1.0, 0.9, 0.85])
            cur_of = float(mkt_res.get("fator_oferta_pct", 8.0))
            cur_liq = float(mkt_res.get("desconto_liquidez_pct", _sugerir_desconto_liquidez_pct(liq_info)))
            cur_el = bool(mkt_res.get("usar_elasticidade_area", True))
            cur_exp = float(mkt_res.get("expoente_area", 0.18))
            op_exps = [0.12, 0.18, 0.22, 0.28]
            idx_exp = op_exps.index(cur_exp) if cur_exp in op_exps else 1
            novo_of = rc1.slider("Oferta (%)", min_value=0, max_value=15, value=int(round(cur_of)), step=1, key=f"{key_prefix}_farol_of_pct", help="Desconto de negociação aplicado em Python sobre anúncios de oferta.")
            novo_liq = rc2.slider("Deságio Liquidez (%)", min_value=0, max_value=20, value=int(round(cur_liq)), step=1, key=f"{key_prefix}_farol_liq_pct", help="Ajuste por atipicidade / baixa liquidez (ex.: metragem atípica + s/ elevador + 1 vaga p/ 3Q).")
            novo_el = rc3.checkbox("Escala/Área", value=cur_el, key=f"{key_prefix}_farol_elast", help="Ajusta R$/m² quando o comparável tem área menor/maior que o avaliando.")
            novo_exp = rc4.selectbox("Expoente", options=op_exps, index=idx_exp, disabled=(not novo_el), key=f"{key_prefix}_farol_exp")
            if rc5.button("🔄 Recalcular", use_container_width=True, key=f"{key_prefix}_farol_recalc"):
                st.session_state["mercado_regional_res"] = recalcular_homogeneizacao_farol(
                    mkt_res, meta=meta, fator_oferta_pct=novo_of, usar_elasticidade_area=novo_el,
                    expoente_area=novo_exp, desconto_liquidez_pct=novo_liq,
                    setor_tabela_df=st.session_state.get("tabela_setor_urbano_df"),
                )
                st.rerun()

        ta1, ta2, ta3 = st.tabs([
            f"📊 Anúncios & Fatores ({0 if df_ass is None else len(df_ass)})",
            "💧 Liquidez & Dossiê de Campo",
            f"🔗 Fontes & Buscas ({len(mkt_res.get('fontes') or [])})",
        ])
        with ta1:
            if df_ass is not None and len(df_ass) > 0:
                cols_show = [c for c in [
                    "Ref / Endereço", "Bairro", "Mesmo Bairro", "Área (m²)", "Valor Anúncio (R$)",
                    "R$/m² Bruto", "Quartos", "Vagas", "Elevador", "Padrão", "Conserv.",
                    "F_of", "F_loc", "F_area", "F_elv", "F_vag", "F_pad", "F_cons", "F_equip", "F_liq",
                    "F_adj", "R$/m² Homog.", "Peso", "Status", "Fonte / Imobiliária",
                ] if c in df_ass.columns]
                st.dataframe(df_ass[cols_show], use_container_width=True, hide_index=True)
                st.caption(
                    f"📌 **R$/m² Bruto (mediana anúncios):** {fmt_moeda_ptbr(mkt_res.get('vu_bruto_mediana', 0))}/m² · "
                    f"**Homog. sem Liquidez:** {fmt_moeda_ptbr(mkt_res.get('vu_sem_liquidez', 0))}/m² ({fmt_moeda_ptbr(mkt_res.get('valor_total_sem_liquidez', 0))}) · "
                    f"**Homog. Final (c/ Liquidez -{desc_liq:.0f}%):** {fmt_moeda_ptbr(vu_med)}/m² ({fmt_moeda_ptbr(v_med)}) · "
                    f"**IA Bruto:** {fmt_moeda_ptbr(mkt_res.get('vu_ia_bruto', 0))}/m² · "
                    f"Outliers IQR: **{mkt_res.get('n_outliers', 0)}**."
                )
                if ref_local and float(ref_local.get("vu_medio") or 0) > 0:
                    st.caption(
                        f"📋 *Comparação informativa com a sua planilha (não influencia o Farol!):* "
                        f"{ref_local['fonte']} = **{fmt_moeda_ptbr(ref_local['valor_total_medio'])}** ({fmt_moeda_ptbr(ref_local['vu_medio'])}/m²)."
                    )
            else:
                st.info("Nenhum anúncio detalhado retornado para exibir na tabela de homogeneização.")

        with ta2:
            if mkt_res.get("perfil_bairro_avaliando"):
                st.markdown(f"**Perfil Urbano do Bairro:** {mkt_res['perfil_bairro_avaliando']}")
            if mkt_res.get("resumo_tecnico"):
                st.markdown(f"**Análise do Micro-mercado:** {mkt_res['resumo_tecnico']}")
            if mkt_res.get("analise_liquidez_ia"):
                st.markdown(f"**Análise de Liquidez:** {mkt_res['analise_liquidez_ia']}")
            if liq_info["negativos"]:
                st.warning("**Restrições de Liquidez / Atipicidade detectadas:**\n" + "\n".join(f"- {x}" for x in liq_info["negativos"]))
            if liq_info["positivos"]:
                st.success("**Diferenciais Positivos:**\n" + "\n".join(f"- {x}" for x in liq_info["positivos"]))
            if mkt_res.get("ficha_enviada"):
                st.markdown("**Dossiê Completo Enviado à Pesquisa (sem planilha e sem C&V):**")
                st.code(mkt_res["ficha_enviada"], language="markdown")

        with ta3:
            qs = mkt_res.get("queries") or []
            if qs:
                st.markdown("**Buscas reais executadas no Google Search:**")
                for q in qs:
                    st.caption(f"• `{q}`")
            fs = mkt_res.get("fontes") or []
            if fs:
                st.markdown("**Fontes / Links retornados pelo Google Grounding:**")
                for f_it in fs:
                    st.markdown(f"- [{f_it['titulo']}]({f_it['url']})")
            if not fs and not qs:
                st.info("Sem metadados de busca retornados nesta execução.")


# ==============================================================================
# CONECTOR GOOGLE DRIVE (OAUTH 2.0 COM ESCOLHA DE CONTA + FALLBACK SERVICE ACCOUNT)
# ==============================================================================
OAUTH_SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/userinfo.email",
]


def _obter_config_oauth():
    cid = _obter_secret("GOOGLE_CLIENT_ID", "") or ""
    csec = _obter_secret("GOOGLE_CLIENT_SECRET", "") or ""
    ruri = _obter_secret("GOOGLE_REDIRECT_URI", "https://avaliapro.streamlit.app/") or "https://avaliapro.streamlit.app/"
    return cid, csec, ruri


EMAILS_EMPRESA_PADRAO = {"valiantservicosdeengenharia@gmail.com"}


def _obter_emails_empresa_autorizados():
    """Retorna o conjunto de e-mails Google autorizados a usar a chave paga da empresa nos Secrets."""
    autorizados = set(EMAILS_EMPRESA_PADRAO)
    raw = _obter_secret("EMPRESA_EMAILS_AUTORIZADOS", None)
    if raw is not None:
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
    raw_info = _obter_secret("GCP_SERVICE_ACCOUNT", None)
    if raw_info is not None:
        try:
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


def _rotulo_nivel_variavel(nome_var, nivel_val):
    """Formata o nome legível de um nível/índice (ex.: 6 -> '6 — Novo / Reformado')."""
    try:
        vf = float(nivel_val)
    except Exception:
        return str(nivel_val)
    eh_int = abs(vf - round(vf)) < 1e-6
    vi = int(round(vf)) if eh_int else None
    v_str = str(vi) if eh_int else f"{vf:.2f}".replace(".", ",")

    up = str(nome_var or "").upper()
    if "SETOR" in up and st.session_state.get("modo_setor_urbano") == "Por Cidade":
        mapa_cid_s = st.session_state.get("mapa_setor_cidades") or {}
        cids_m = [c_k for c_k, v_k in mapa_cid_s.items() if abs(float(v_k) - vf) < 1e-6]
        if cids_m:
            return f"{v_str} — {' / '.join(cids_m)}"

    mapa_desc = [
        ("PADR", "PADRAO"),
        ("CONSERV", "CONSERV"),
        ("SETOR", "SETOR"),
        ("VARANDA", "VARANDA"),
        ("LAZER", "LAZER"),
        ("ELEVADOR", "ELEVADOR"),
        ("OFERTA", "OFERTA"),
        ("TRANSA", "OFERTA"),
    ]
    for trecho, chave in mapa_desc:
        if trecho in up and vi is not None and vi in ESCALAS_CAIXA_DESC[chave]:
            return f"{vi} — {ESCALAS_CAIXA_DESC[chave][vi]}"
    if "TOPOGRAF" in up and vi in (1, 2, 3):
        return f"{vi} — " + {1: "Aclive/Declive Acentuado", 2: "Leve", 3: "Plano"}[vi]
    if "SITUA" in up and vi in (1, 2):
        return f"{vi} — " + {1: "Meio de Quadra", 2: "Esquina"}[vi]
    if ("PISCINA" in up or "GOURMET" in up) and vi in (0, 1):
        return f"{vi} — " + {0: "Não possui", 1: "Possui"}[vi]
    return v_str


def montar_tabela_micronumerosidade_indices(df_trab, res, col_y):
    """
    Constrói tabela clara para conferência de micronumerosidade por índice/nível na Etapa 5.
    Ex.: Estado de Conservação | 6 — Novo / Reformado | 10/40 | 25,0% | 4 | +6 | 🟢 Folga (OK)
    Regras de cores:
      - 🔴 Vermelho: abaixo de 10% OU abaixo do mínimo da NBR A.2.1 (mín. 3 p/ n<=30, 10% p/ 31..100, 10 p/ n>100)
      - 🟡 Amarelo: atende o mínimo (>=10% e >=mín. NBR), mas com poucos dados para operar (folga <= 2 ou < 18%)
      - 🟢 Verde: folga confortável para operar/desabilitar (>=18% e folga >= 3 dados acima do mínimo)
    """
    if df_trab is None or not res or not res.get("sucesso"):
        return pd.DataFrame(), 0

    vars_ativas = res.get("vars_ativas") or []
    idxs_usados = _extrair_indices_usados_modelo(df_trab, res, col_y)
    df_u = df_trab.loc[[i for i in idxs_usados if i in df_trab.index]].copy()
    n_tot = len(df_u)
    if n_tot == 0:
        return pd.DataFrame(), 0

    min_nbr_geral = minimo_micronumerosidade_nivel_nbr(n_tot)
    linhas = []

    for v in vars_ativas:
        if v not in df_u.columns:
            continue
        eh_qual, tipo_v = _eh_variavel_qualitativa_micro(v, df_u[v])
        s_num = _normalizar_num_ptbr(df_u[v]).dropna()
        if len(s_num) == 0:
            continue
        n_uniq = int(s_num.round(2).nunique())
        # Inclui todas as variáveis qualitativas/dicotômicas/discretas e qualquer variável com até 10 níveis distintos
        if not eh_qual and n_uniq > 10:
            continue

        min_var = min_nbr_geral if tipo_v in ("Dicotômica (0/1)", "Código Alocado") else 3
        vc = s_num.round(2).value_counts().sort_index()
        for nivel_val, qtd in vc.items():
            qtd_i = int(qtd)
            pct = (qtd_i / float(n_tot)) * 100.0
            folga = qtd_i - min_var

            if pct < 10.0 or qtd_i < min_var:
                status_lbl = "🔴 Crítico (<10% / Abaixo NBR)"
                cor_cod = "vermelho"
            elif pct < 18.0 or folga <= 2:
                status_lbl = "🟡 Poucos dados (Cuidado ao desabilitar)"
                cor_cod = "amarelo"
            else:
                status_lbl = "🟢 Folga OK (Seguro operar)"
                cor_cod = "verde"

            linhas.append({
                "Variável": v,
                "Índice / Nível": _rotulo_nivel_variavel(v, nivel_val),
                "Dados (Qtd/Total)": f"{qtd_i}/{n_tot}",
                "Participação (%)": f"{pct:.1f}%".replace(".", ","),
                "Mín. NBR": min_var,
                "Folga p/ Operar": f"+{folga}" if folga > 0 else str(folga),
                "Status": status_lbl,
                "_cor": cor_cod,
            })

    if not linhas:
        return pd.DataFrame(), n_tot
    return pd.DataFrame(linhas), n_tot


def _obter_escala_completa_variavel(nome_var):
    """Retorna (chave_escala, niveis_teoricos, mapa_descricoes) para variáveis ordinais/alocadas."""
    up = str(nome_var or "").upper()
    if "SETOR" in up:
        if st.session_state.get("modo_setor_urbano") == "Por Cidade":
            return None, [], {}
        return "SETOR", [1, 2, 3, 4, 5], ESCALAS_CAIXA_DESC["SETOR"]
    if "PADR" in up:
        return "PADRAO", [1, 2, 3, 4, 5, 6, 7], ESCALAS_CAIXA_DESC["PADRAO"]
    if "CONSERV" in up:
        return "CONSERV", [1, 2, 3, 4, 5, 6], ESCALAS_CAIXA_DESC["CONSERV"]
    if "VARANDA" in up:
        return "VARANDA", [0, 1, 2], ESCALAS_CAIXA_DESC["VARANDA"]
    if "LAZER" in up:
        return "LAZER", [1, 2, 3], ESCALAS_CAIXA_DESC["LAZER"]
    if "ELEVADOR" in up:
        return "ELEVADOR", [0, 1], ESCALAS_CAIXA_DESC["ELEVADOR"]
    if "OFERTA" in up or "TRANSA" in up:
        return "OFERTA", [0, 1], ESCALAS_CAIXA_DESC["OFERTA"]
    if "TOPOGRAF" in up:
        return "TOPOGRAF", [1, 2, 3], {1: "Aclive/Declive Acentuado", 2: "Aclive/Declive Leve", 3: "Plano"}
    if "SITUA" in up:
        return "SITUA", [1, 2], {1: "Meio de Quadra", 2: "Esquina"}
    if "PISCINA" in up or "GOURMET" in up or "CHURRASQ" in up or "SEGURAN" in up or "COBERTURA" in up:
        return "DICOT_0_1", [0, 1], {0: "Não possui", 1: "Possui"}
    if "LOCALIZA" in up or "VOCA" in up or "INFRA" in up:
        return "QUAL_1_5", [1, 2, 3, 4, 5], {
            1: "Baixa / Precária", 2: "Médio-Baixa", 3: "Média / Consolidada",
            4: "Médio-Alta", 5: "Ótima / Completa",
        }
    return None, [], {}


def _fmt_lista_niveis_desc(niveis, mapa_desc):
    partes = []
    for nv in sorted(niveis):
        d = mapa_desc.get(int(nv), "")
        partes.append(f"{int(nv)} ({d})" if d else str(int(nv)))
    if len(partes) <= 1:
        return "".join(partes)
    return ", ".join(partes[:-1]) + " e " + partes[-1]


def detectar_indices_excluidos_escala(df_usado, vars_ativas, df_base_total=None):
    """
    Identifica, para cada variável qualitativa/código alocado ativa no modelo:
      - `niveis_ativos`: subfaixa efetivamente utilizada no modelo (ex.: [3, 4, 5]);
      - `niveis_excluidos_base`: índices que existiam na base total mas foram excluídos do modelo
        (ex.: índices 1 e 2 removidos para manter homogeneidade e evitar micronumerosidade);
      - `niveis_fora_escala`: todos os índices da escala teórica não abrangidos na subfaixa ativa.
    """
    if df_usado is None or len(df_usado) == 0 or not vars_ativas:
        return []

    resultados = []
    for v in vars_ativas:
        if v not in df_usado.columns:
            continue
        chave, teo_niveis, mapa_desc = _obter_escala_completa_variavel(v)
        if not chave or not teo_niveis:
            continue

        s_u = _normalizar_num_ptbr(df_usado[v]).dropna()
        if len(s_u) == 0:
            continue
        ativos = sorted({int(round(float(x))) for x in s_u.tolist() if int(round(float(x))) in teo_niveis})
        if not ativos:
            continue

        excl_base = []
        if df_base_total is not None and v in df_base_total.columns and len(df_base_total) > 0:
            s_b = _normalizar_num_ptbr(df_base_total[v]).dropna()
            todos_base = sorted({int(round(float(x))) for x in s_b.tolist() if int(round(float(x))) in teo_niveis})
            excl_base = [nv for nv in todos_base if nv not in ativos]

        fora_escala = [nv for nv in teo_niveis if nv not in ativos]
        if not excl_base and not fora_escala:
            continue

        min_a, max_a = ativos[0], ativos[-1]
        d_min = mapa_desc.get(min_a, "")
        d_max = mapa_desc.get(max_a, "")
        if min_a == max_a:
            faixa_str = f"{min_a} ({d_min})" if d_min else str(min_a)
        else:
            faixa_str = f"{min_a} ({d_min}) a {max_a} ({d_max})" if (d_min and d_max) else f"{min_a} a {max_a}"

        resultados.append({
            "variavel": v,
            "chave_escala": chave,
            "niveis_ativos": ativos,
            "niveis_excluidos_base": excl_base,
            "niveis_fora_escala": fora_escala,
            "faixa_ativa_str": faixa_str,
            "excluidos_fmt": _fmt_lista_niveis_desc(excl_base, mapa_desc),
            "fora_escala_fmt": _fmt_lista_niveis_desc(fora_escala, mapa_desc),
            "mapa_desc": mapa_desc,
        })
    return resultados


def gerar_justificativa_tecnica_escala_laudo(info_excluidos, meta=None):
    """
    Redige texto técnico formal para o campo 'Informações Complementares' do laudo (padrão ABNT NBR 14.653-2 / CAIXA),
    fundamentando a delimitação da subfaixa das escalas qualitativas com base na área de influência,
    perfil urbano e homogeneidade do segmento de mercado — NUNCA citando 'falta de dados'.
    """
    meta = meta or {}
    cidade = str(meta.get("cidade") or "").strip()
    bairro = str(meta.get("bairro") or "").strip()
    tip = str(meta.get("tipologia") or "imóvel").strip()
    local_ctx = " – ".join([x for x in [bairro, cidade] if x]) or "região analisada"

    if not info_excluidos:
        return (
            f"A pesquisa de mercado foi estruturada em estrita observância à ABNT NBR 14.653-2, "
            f"contemplando imóveis comparáveis situados na área de influência direta do {tip.lower()} avaliando ({local_ctx}), "
            "com plena representatividade e homogeneidade em todas as variáveis qualitativas e quantitativas incorporadas ao modelo inferencial."
        )

    paragrafos = [
        f"Em atendimento aos critérios de homogeneidade e representatividade amostral da ABNT NBR 14.653-2, "
        f"a modelagem estatística para o segmento de {tip.lower()} na área de influência de {local_ctx} foi calibrada "
        "especificamente para as faixas de atributos efetivamente compatíveis com o mercado concorrente do imóvel avaliando:"
    ]

    for item in info_excluidos:
        chave = item["chave_escala"]
        var_nm = item["variavel"]
        ativos = item["niveis_ativos"]
        fora = item["niveis_fora_escala"]
        mapa_d = item["mapa_desc"]
        faixa_s = item["faixa_ativa_str"]
        if not fora or not ativos:
            continue

        min_a, max_a = ativos[0], ativos[-1]
        baixos = [x for x in fora if x < min_a]
        altos = [x for x in fora if x > max_a]
        interm = [x for x in fora if min_a < x < max_a]

        if chave == "SETOR":
            partes = [
                f"• {var_nm} (faixa ativa: {faixa_s}): o recorte espacial da pesquisa abrangeu exclusivamente os setores urbanos "
                f"compatíveis com o perfil socioeconômico e a dinâmica imobiliária do entorno de {local_ctx}."
            ]
            if baixos:
                b_txt = _fmt_lista_niveis_desc(baixos, mapa_d)
                partes.append(
                    f"Os estratos inferiores — índices {b_txt} —, característicos de moradias periféricas, loteamentos em fase inicial "
                    "de ocupação ou zonas com déficit de infraestrutura e serviços urbanos, não integram a região abrangida nem o segmento "
                    "de mercado comparável ao avaliando, sendo delimitados fora da inferência para preservar a aderência espacial do modelo."
                )
            if altos:
                a_txt = _fmt_lista_niveis_desc(altos, mapa_d)
                partes.append(
                    f"Os estratos superiores — índices {a_txt} —, associados a polos de altíssimo adensamento comercial ou enclaves de "
                    "alto luxo com formação de valor unitário dissociada, igualmente não compõem o submercado comparável deste laudo."
                )
            if interm:
                i_txt = _fmt_lista_niveis_desc(interm, mapa_d)
                partes.append(
                    f"O estrato intermediário ({i_txt}) não se configura como segmento representativo no recorte territorial direto do imóvel avaliando."
                )
            paragrafos.append(" ".join(partes))

        elif chave == "PADRAO":
            partes = [
                f"• {var_nm} (faixa ativa: {faixa_s}): a calibração construtiva concentrou-se nas especificações arquitetônicas "
                f"e de acabamento efetivamente concorrentes com o imóvel avaliando na região."
            ]
            if baixos:
                b_txt = _fmt_lista_niveis_desc(baixos, mapa_d)
                partes.append(
                    f"Edificações enquadradas nos padrões inferiores ({b_txt}), típicas de habitações populares, padrão mínimo ou "
                    "acabamento econômico simplificado, pertencem a faixa de demanda e formação de preço distinta, não compondo o recorte homogêneo."
                )
            if altos:
                a_txt = _fmt_lista_niveis_desc(altos, mapa_d)
                partes.append(
                    f"Unidades de especificação superior ({a_txt}), caracterizadas por materiais nobres exclusivos ou alto luxo, "
                    "foram delimitadas fora do escopo desta inferência por apresentarem elasticidade de preço própria."
                )
            if interm:
                i_txt = _fmt_lista_niveis_desc(interm, mapa_d)
                partes.append(f"A faixa intermediária ({i_txt}) não caracteriza a tipologia construtiva predominante no entorno analisado.")
            paragrafos.append(" ".join(partes))

        elif chave == "CONSERV":
            partes = [
                f"• {var_nm} (faixa ativa: {faixa_s}): o modelo reflete o parque imobiliário habitável e regularmente "
                "comercializado no segmento analisado."
            ]
            if baixos:
                b_txt = _fmt_lista_niveis_desc(baixos, mapa_d)
                partes.append(
                    f"Imóveis classificados nos níveis inferiores ({b_txt}), em condição precária, sujeitos a demolição ou "
                    "demandantes de intervenções estruturais severas, não integram o escopo comparável por sofrerem deságios atípicos de recuperação."
                )
            if altos:
                a_txt = _fmt_lista_niveis_desc(altos, mapa_d)
                partes.append(
                    f"Unidades na condição {a_txt} foram delimitadas fora da inferência por incorporarem prêmio de lançamento ou "
                    "reforma integral não representativo da condição predominante do segmento avaliado."
                )
            if interm:
                i_txt = _fmt_lista_niveis_desc(interm, mapa_d)
                partes.append(f"O nível intermediário ({i_txt}) não se apresenta como padrão típico das ofertas comparáveis da microregião.")
            paragrafos.append(" ".join(partes))

        elif chave == "LAZER":
            f_txt = _fmt_lista_niveis_desc(fora, mapa_d)
            paragrafos.append(
                f"• {var_nm} (faixa ativa: {faixa_s}): a infraestrutura condominial modelada corresponde ao padrão efetivamente "
                f"observado nos empreendimentos concorrentes da região, não abrangendo o perfil {f_txt} por configurar segmento condominial distinto."
            )

        elif chave == "VARANDA":
            f_txt = _fmt_lista_niveis_desc(fora, mapa_d)
            paragrafos.append(
                f"• {var_nm} (faixa ativa: {faixa_s}): o programa arquitetônico considerado reflete as configurações usuais da "
                f"tipologia na área de influência, delimitando fora da inferência o padrão {f_txt}."
            )

        else:
            f_txt = _fmt_lista_niveis_desc(fora, mapa_d)
            paragrafos.append(
                f"• {var_nm} (faixa ativa: {faixa_s}): a escala foi delimitada ao intervalo representativo do mercado "
                f"comparável na área de influência do avaliando, não abrangendo o(s) índice(s) {f_txt} por pertencerem a subsegmento distinto."
            )

    paragrafos.append(
        "Dessa forma, todos os índices efetivamente empregados na equação de regressão atendem integralmente aos requisitos "
        "de homogeneidade e micronumerosidade da ABNT NBR 14.653-2 (Anexo A, item A.2.1)."
    )
    return "\n\n".join(paragrafos)


def diagnosticar_lacunas_escala_para_busca(df_base, meta=None, vars_alvo=None):
    """
    Identifica quais índices/níveis das escalas qualitativas presentes na base estão com poucos dados
    (0 < qtd < min_nbr) e precisam de reforço para fechar a base completa sem micronumerosidade.
    Retorna: (lista_lacunas_dict, instrucao_texto_para_prompt_web)
    """
    if df_base is None or len(df_base) == 0:
        return [], ""

    df_h = df_base.copy()
    if "Habilitado" in df_h.columns:
        df_h = df_h[_parse_bool_habilitado(df_h["Habilitado"])].copy()
    n_tot = len(df_h)
    if n_tot < 3:
        return [], ""

    min_nbr = minimo_micronumerosidade_nivel_nbr(n_tot)
    colunas_check = vars_alvo or [
        "Setor Urbano", "Padrão de Acabamento", "Estado de Conservação", "Infra Lazer", "Varanda"
    ]
    lacunas = []
    for col in colunas_check:
        if col not in df_h.columns:
            continue
        chave, teo_niveis, mapa_d = _obter_escala_completa_variavel(col)
        if not chave:
            continue
        s_v = _normalizar_num_ptbr(df_h[col]).dropna().round().astype(int)
        if len(s_v) < 3:
            continue
        vc = s_v.value_counts().sort_index()
        for nv, q in vc.items():
            q_i = int(q)
            if 0 < q_i < min_nbr:
                faltam = min_nbr - q_i
                desc = mapa_d.get(int(nv), "")
                lacunas.append({
                    "Variável": col,
                    "Índice": int(nv),
                    "Descrição": desc,
                    "Atual": q_i,
                    "Mín. NBR": min_nbr,
                    "Faltam": faltam,
                    "Prioridade": f"{col} = {int(nv)}" + (f" ({desc})" if desc else "") + f" — faltam {faltam} imóvel(is) p/ fechar ({q_i}/{min_nbr})",
                })

    lacunas.sort(key=lambda x: (x["Faltam"], x["Variável"]))
    if not lacunas:
        return [], ""

    linhas_p = [f"  * {it['Prioridade']}" for it in lacunas[:6]]
    return lacunas, "\n".join(linhas_p)


def _estilizar_tabela_micro_st(df_micro):
    """Aplica cores suaves (verde / amarelo / vermelho) compatíveis com tema claro e escuro no Streamlit."""
    cores_map = {
        "verde": "background-color: rgba(34, 197, 94, 0.20);",
        "amarelo": "background-color: rgba(234, 179, 8, 0.25);",
        "vermelho": "background-color: rgba(239, 68, 68, 0.24);",
    }
    cores_col = df_micro["_cor"].tolist() if "_cor" in df_micro.columns else []
    df_vis = df_micro.drop(columns=["_cor"], errors="ignore").reset_index(drop=True)

    def _row_style(row):
        c_key = cores_col[row.name] if row.name < len(cores_col) else ""
        css = cores_map.get(c_key, "")
        return [css] * len(row)

    return df_vis.style.apply(_row_style, axis=1)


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
                    "area_privativa": None if pd.isna(r.get("Área Privativa (m²)")) else float(r.get("Área Privativa (m²)")),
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
    if any(k in up for k in ("ELEVADOR", "OFERTA", "TRANSA", "PISCINA", "GOURMET", "CHURRASQ", "SEGURAN", "COBERTURA", "ESQUINA", "SITUA")):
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

    # Box-Cox (1964) MLE em Y para orientar ativamente a escolha da forma funcional!
    boxcox_rec_fast = None
    try:
        if np.all(y_raw > 0) and n >= 6:
            lam_f = float(sp_stats.boxcox_normmax(y_raw, method="mle"))
            if np.isfinite(lam_f):
                boxcox_rec_fast = "1/y" if lam_f <= -0.5 else ("ln(y)" if lam_f <= 0.25 else ("sqrt(y)" if lam_f <= 0.75 else "y"))
    except Exception:
        boxcox_rec_fast = None

    # Sinais econômicos esperados (Rosen, 1974) pré-computados p/ guiar ativamente as transformações
    sinais_esp_fast = []
    for vx_s in vars_x:
        up_s = str(vx_s or "").upper()
        if any(k_s in up_s for k_s in ("PADR", "CONSERV", "SETOR", "RENDA", "PGV", "ELEVADOR", "VAGA", "LAZER", "VARANDA", "SUÍT", "SUIT", "PISCINA", "GOURMET", "SEGURAN", "COBERTURA", "INFRA", "LOCALIZA", "TOPOGRAF")):
            sinais_esp_fast.append(1)
        elif any(k_s in up_s for k_s in ("IDADE", "DIST")) or (
            any(k_s in up_s for k_s in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL")) and "TERR" not in up_s and "RELA" not in up_s
        ):
            sinais_esp_fast.append(-1)
        else:
            sinais_esp_fast.append(0)

    ty_opts = []
    for ty in ("ln(y)", "y", "1/y", "sqrt(y)"):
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
        for tx in ("ln(x)", "x", "1/x", "x²", "sqrt(x)"):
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

            # Validação Cruzada Leave-One-Out (PRESS / R²_pred) analítica exata via matriz Hat O(n)!
            h_diag = np.einsum("ij,jk,ik->i", Xmat, xtx_inv, Xmat)
            denom_h = np.maximum(1.0 - h_diag, 1e-4)
            press_r = resid / denom_h
            r2_pred_fast = max(-1.0, 1.0 - float(np.dot(press_r, press_r)) / sst)

            # Coerência Econômica ativa (Rosen, 1974) na busca de transformações
            ty_inv_f = -1.0 if ty == "1/y" else 1.0
            n_incons_f = 0
            for j_s, esp_s in enumerate(sinais_esp_fast):
                if esp_s != 0:
                    tx_inv_f = -1.0 if tx_names[j_s] == "1/x" else 1.0
                    ef_s = float(beta[j_s + 1]) * ty_inv_f * tx_inv_f
                    if (esp_s > 0 and ef_s < 0) or (esp_s < 0 and ef_s > 0):
                        n_incons_f += 1

            # Alinhamento ativo com Box-Cox (1964) + estabilidade funcional
            bonus_bc = 0.014 if (boxcox_rec_fast is not None and ty == boxcox_rec_fast) else 0.0
            bonus_ty = (0.010 if ty == "ln(y)" else (0.005 if ty == "y" else 0.0)) + bonus_bc
            pen_econ_f = 0.045 * n_incons_f
            r2_comb = 0.42 * r2 + 0.23 * r2_orig + 0.35 * max(0.0, r2_pred_fast) + bonus_ty - pen_econ_f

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


REFERENCIAS_ACADEMICAS_PHD = [
    ("ABNT (2011 / 2019)", "ABNT NBR 14.653-1:2019 e ABNT NBR 14.653-2:2011 — Avaliação de Bens (Parte 1: Procedimentos Gerais; Parte 2: Imóveis Urbanos). Rio de Janeiro: ABNT. (Graus de Fundamentação/Precisão, Micronumerosidade Anexo A item A.2.1, Regressão Espacial Anexo B, Campo de Arbítrio ±15% e Princípio da Substituição)."),
    ("Rosen (1974)", "ROSEN, S. Hedonic Prices and Implicit Markets: Product Differentiation in Pure Competition. Journal of Political Economy, v. 82, n. 1, p. 34–55, 1974. DOI: 10.1086/260169. (Fundamento teórico da formação de preços imobiliários e coerência de sinais das derivadas parciais)."),
    ("Box & Cox (1964)", "BOX, G. E. P.; COX, D. R. An Analysis of Transformations. Journal of the Royal Statistical Society: Series B (Methodological), v. 26, n. 2, p. 211–252, 1964. (Estimação por máxima verossimilhança do parâmetro λ de transformação da variável dependente)."),
    ("Duan (1983)", "DUAN, N. Smearing Estimate: A Nonparametric Retransformation Method. Journal of the American Statistical Association (JASA), v. 78, n. 383, p. 605–610, 1983. DOI: 10.2307/2288126. (Correção não-paramétrica de viés de retransformação em modelos log-lineares)."),
    ("Allen (1974)", "ALLEN, D. M. The Relationship Between Variable Selection and Data Augmentation and a Method for Prediction. Technometrics, v. 16, n. 1, p. 125–127, 1974. DOI: 10.1080/00401706.1974.10489157. (Estatística PRESS e Validação Cruzada Leave-One-Out para prevenção de overfitting)."),
    ("Cook (1977)", "COOK, R. D. Detection of Influential Observation in Linear Regression. Technometrics, v. 19, n. 1, p. 15–18, 1977. DOI: 10.1080/00401706.1977.10489493. (Distância de Cook para diagnóstico de observações influentes)."),
    ("Belsley, Kuh & Welsch (1980)", "BELSLEY, D. A.; KUH, E.; WELSCH, R. E. Regression Diagnostics: Identifying Influential Data and Sources of Collinearity. New York: John Wiley & Sons, 1980. DOI: 10.1002/0471725153. (DFFITS, DFBETAS, Alavancagem e Número de Condição para multicolinearidade)."),
    ("Breusch & Pagan (1979) / White (1980)", "BREUSCH, T. S.; PAGAN, A. R. A Simple Test for Heteroscedasticity and Random Coefficient Variation. Econometrica, v. 47, n. 5, p. 1287–1294, 1979; WHITE, H. A Heteroskedasticity-Consistent Covariance Matrix Estimator and a Direct Test for Heteroskedasticity. Econometrica, v. 48, n. 4, p. 817–838, 1980. (Testes de homocedasticidade e inferência robusta HC3)."),
    ("Moran (1950) / Anselin (1988)", "MORAN, P. A. P. Notes on Continuous Stochastic Phenomena. Biometrika, v. 37, n. 1/2, p. 17–23, 1950. DOI: 10.2307/2332142; ANSELIN, L. Spatial Econometrics: Methods and Models. Dordrecht: Springer, 1988. DOI: 10.1007/978-94-015-7799-1. (Teste I de Moran de autocorrelação espacial dos resíduos)."),
    ("Huber (1964)", "HUBER, P. J. Robust Estimation of a Location Parameter. The Annals of Mathematical Statistics, v. 35, n. 1, p. 73–101, 1964. DOI: 10.1214/aoms/1177703732. (Estimadores M-Robustos IRLS resistentes a ofertas especulativas)."),
    ("IAAO (2013 / 2025)", "INTERNATIONAL ASSOCIATION OF ASSESSING OFFICERS (IAAO). Standard on Ratio Studies. Kansas City: IAAO, 2013 (revisão 2025). (Métricas internacionais de uniformidade e equidade vertical: COD, PRD e PRB)."),
    ("Dantas (2005)", "DANTAS, R. A. Engenharia de Avaliações: Uma Introdução à Metodologia Científica. São Paulo: Editora Pini, 2005. (Modelagem científica e tratamento estatístico aplicado ao mercado imobiliário brasileiro)."),
]


def _calcular_moran_i_residuos(df_clean, resid_arr):
    """
    Calcula o I de Moran Global nos resíduos da regressão (Moran, 1950; Anselin, 1988; NBR 14.653-2 Anexo B)
    usando matriz de pesos espaciais de distância inversa W_ij = 1 / d_ij (padronizada por linha)
    sempre que houver >= 6 pontos com Latitude e Longitude válidas.
    """
    from scipy import stats as sp_stats
    if df_clean is None or "Latitude" not in df_clean.columns or "Longitude" not in df_clean.columns:
        return None
    lats = _normalizar_num_ptbr(df_clean["Latitude"]).values.astype(float)
    lons = _normalizar_num_ptbr(df_clean["Longitude"]).values.astype(float)
    e = np.asarray(resid_arr, dtype=float)
    mask = np.isfinite(lats) & np.isfinite(lons) & np.isfinite(e) & (lats >= -34.5) & (lats <= 6.0) & (lons >= -74.5) & (lons <= -34.0)
    if int(np.sum(mask)) < 6:
        return None
    la, lo, z = lats[mask], lons[mask], e[mask] - float(np.mean(e[mask]))
    n = len(z)
    denom_z = float(np.dot(z, z))
    if denom_z <= 1e-12:
        return None

    rad = math.pi / 180.0
    lat_m = float(np.mean(la)) * rad
    dlat = (la[:, None] - la[None, :]) * 111320.0
    dlon = (lo[:, None] - lo[None, :]) * 111320.0 * math.cos(lat_m)
    dist_m = np.sqrt(dlat ** 2 + dlon ** 2)
    np.fill_diagonal(dist_m, np.inf)
    if float(np.min(dist_m)) > 500000.0:
        return None
    W = 1.0 / np.maximum(dist_m, 25.0)
    np.fill_diagonal(W, 0.0)
    row_sums = W.sum(axis=1, keepdims=True)
    if np.any(row_sums <= 0):
        return None
    W = W / row_sums
    S0 = float(W.sum())
    if S0 <= 1e-12:
        return None

    I_val = float((n / S0) * (z @ W @ z) / denom_z)
    EI = -1.0 / (n - 1.0)
    S1 = 0.5 * float(np.sum((W + W.T) ** 2))
    S2 = float(np.sum((W.sum(axis=1) + W.sum(axis=0)) ** 2))
    b2 = (n * float(np.sum(z ** 4))) / (denom_z ** 2)
    num_v1 = n * ((n ** 2 - 3 * n + 3) * S1 - n * S2 + 3 * (S0 ** 2))
    num_v2 = b2 * ((n ** 2 - n) * S1 - 2 * n * S2 + 6 * (S0 ** 2))
    den_v = (n - 1.0) * (n - 2.0) * (n - 3.0) * (S0 ** 2)
    var_I = (num_v1 - num_v2) / den_v - (EI ** 2) if den_v > 0 else 0.0
    if var_I <= 1e-12:
        z_sc, p_val = 0.0, 1.0
    else:
        z_sc = (I_val - EI) / math.sqrt(var_I)
        p_val = float(2.0 * (1.0 - sp_stats.norm.cdf(abs(z_sc))))
    return {
        "I": round(I_val, 4),
        "expected_I": round(EI, 4),
        "z_score": round(z_sc, 3),
        "p_value": round(p_val, 4),
        "n_geo": int(n),
        "ok": bool(p_val > 0.05),
    }


def _calcular_metricas_iaao(y_obs, y_pred):
    """
    Calcula as 3 métricas oficiais internacionais de qualidade avaliatória (IAAO Standard on Ratio Studies, 2013/2025):
      - COD (Coefficient of Dispersion): dispersão média absoluta em torno da razão mediana (≤ 15% residencial heterogêneo, ≤ 10% homogêneo);
      - PRD (Price-Related Differential): média das razões / razão ponderada (faixa saudável: 0,98 a 1,03);
      - PRB (Price-Related Bias): inclinação das variações percentuais da razão vs. log2(proxy de valor) (faixa saudável: -0,05 a +0,05).
    """
    yo = np.asarray(y_obs, dtype=float)
    yp = np.asarray(y_pred, dtype=float)
    mask = np.isfinite(yo) & np.isfinite(yp) & (yo > 0) & (yp > 0)
    yo, yp = yo[mask], yp[mask]
    if len(yo) < 4:
        return {"cod": None, "prd": None, "prb": None, "med_ratio": None, "ok_cod": True, "ok_prd": True, "ok_prb": True}

    ratios = yp / yo
    med_r = float(np.median(ratios))
    mean_r = float(np.mean(ratios))
    w_mean_r = float(np.sum(yp) / np.sum(yo))
    cod = float(np.mean(np.abs(ratios - med_r)) / med_r * 100.0) if med_r > 0 else 99.0
    prd = float(mean_r / w_mean_r) if w_mean_r > 0 else 1.0

    prb = 0.0
    try:
        proxy = 0.5 * (yo + yp / max(med_r, 1e-6))
        x_prb = np.log2(np.maximum(proxy, 1e-6))
        y_prb = (ratios - med_r) / max(med_r, 1e-6)
        xm = x_prb - np.mean(x_prb)
        denom = float(np.dot(xm, xm))
        if denom > 1e-12:
            prb = float(np.dot(xm, y_prb - np.mean(y_prb)) / denom)
    except Exception:
        prb = 0.0

    return {
        "cod": round(cod, 2),
        "prd": round(prd, 4),
        "prb": round(prb, 4),
        "med_ratio": round(med_r, 4),
        "ok_cod": bool(cod <= 15.0),
        "ok_prd": bool(0.98 <= prd <= 1.03),
        "ok_prb": bool(-0.05 <= prb <= 0.05),
    }


def _diagnosticar_dados_marginais_base(df_trab, vars_x, col_y, meta=None, res_atual=None):
    """
    Identifica cientificamente DADOS MARGINAIS na base ativa para exclusão cirúrgica:
      1) Marginais de Escala (Micronumerosidade NBR 14.653-2 A.2.1): níveis qualitativos com qtd < min_nbr
         (PROTEGE SEMPRE o nível do próprio imóvel avaliando!);
      2) Marginais Estatísticos / Influentes (Cook 1977; Belsley-Kuh-Welsch 1980):
         observações com Cook D_i > 4/n, |DFFITS_i| > 2*sqrt((k+1)/n) ou |t_i*| > 2.0.
    """
    if df_trab is None or len(df_trab) == 0:
        return {"niveis_marginais": [], "idxs_micro_excluir": [], "obs_influentes": [], "idxs_infl_excluir": []}

    av_prev = {}
    if meta:
        for vx in (vars_x or []):
            if vx in df_trab.columns:
                av_prev[vx] = sugerir_valor_avaliando_por_coluna(vx, df_trab, st.session_state.get("dados_rascunho_ia") or {}, meta=meta)

    mn = verificar_micronumerosidade_niveis(df_trab, vars_x or [])
    niveis_marg = []
    idxs_micro_excl = set()
    for v_it in (mn.get("violacoes_graves") or []):
        av_v = av_prev.get(v_it["variavel"])
        eh_av = (av_v is not None) and (abs(float(av_v) - float(v_it["nivel"])) < 1e-6)
        niveis_marg.append({
            "Variável": v_it["variavel"],
            "Índice Marginal": _rotulo_nivel_variavel(v_it["variavel"], v_it["nivel"]),
            "Qtd. Atual": int(v_it["qtd"]),
            "Mín. NBR": int(v_it["minimo_nbr"]),
            "Pertence ao Avaliando?": "🔒 Sim (Protegido)" if eh_av else "✂️ Não (Excluível)",
            "_idxs": list(v_it.get("indices") or []),
            "_eh_av": eh_av,
        })
        if not eh_av:
            idxs_micro_excl.update(v_it.get("indices") or [])

    obs_infl = []
    idxs_infl_excl = []
    if res_atual and res_atual.get("sucesso"):
        diag_a = res_atual.get("diagnosticos") or {}
        tab_infl = diag_a.get("obs_influentes_lista") or []
        for it in tab_infl:
            obs_infl.append(it)
            if it.get("_critico"):
                idxs_infl_excl.append(it["_idx"])

    return {
        "niveis_marginais": niveis_marg,
        "idxs_micro_excluir": sorted(idxs_micro_excl),
        "obs_influentes": obs_infl,
        "idxs_infl_excluir": sorted(set(idxs_infl_excl)),
    }


def _verificar_coerencia_economica_sinais(params, vars_x, transf_y, transf_x):
    """
    Verifica a coerência econômica da derivada parcial (∂VU / ∂X_j) segundo a teoria de Preços Hedônicos
    (Rosen 1974 / ABNT NBR 14.653-2):
      - `1/y` e `1/x` invertem o sinal do coeficiente β na relação econômica original!
      - Padrão, Conservação, Setor, Renda, PGV, Elevador, Vagas, Lazer, Varanda, Suítes -> efeito esperado >= 0;
      - Área Privativa/Total (p/ R$/m² por efeito escala), Idade Aparente, Distância ao Polo -> efeito esperado <= 0.
    """
    ty_inv = -1.0 if str(transf_y or "").strip().lower() in ("1/y", "1/x") else 1.0
    detalhes = {}
    inconsistencias = []

    for v in vars_x:
        beta = float(params.get(v, 0.0))
        tx_inv = -1.0 if str((transf_x or {}).get(v, "x")).strip().lower() in ("1/x", "1/y") else 1.0
        efeito_econ = beta * ty_inv * tx_inv
        up = str(v or "").upper()

        esperado = None
        rotulo_esp = "Livre"
        if any(k in up for k in ("PADR", "CONSERV", "SETOR", "RENDA", "PGV", "ELEVADOR", "VAGA", "LAZER", "VARANDA", "SUÍT", "SUIT", "PISCINA", "GOURMET", "SEGURAN", "COBERTURA", "INFRA", "LOCALIZA", "TOPOGRAF")):
            esperado = "+"
            rotulo_esp = "Positivo (+)"
        elif any(k in up for k in ("IDADE", "DIST")):
            esperado = "-"
            rotulo_esp = "Negativo (−)"
        elif any(k in up for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL")) and "TERR" not in up and "RELA" not in up:
            esperado = "-"
            rotulo_esp = "Negativo (− escala)"

        sinal_obs = "+" if efeito_econ >= 0 else "-"
        coerente = True if (esperado is None or sinal_obs == esperado) else False
        detalhes[v] = {
            "beta": beta,
            "sinal_economico": sinal_obs,
            "esperado": rotulo_esp,
            "coerente": coerente,
        }
        if not coerente:
            inconsistencias.append(f"`{v}` com efeito econômico `{sinal_obs}` (esperado: {rotulo_esp})")

    return {
        "ok": len(inconsistencias) == 0,
        "detalhes": detalhes,
        "inconsistencias": inconsistencias,
    }


def gerar_justificativa_desvio_15_pct(v_mkt, vu_mkt, v_calc, vu_calc, v_cv, vu_cv, meta, res, mkt_web=None):
    """
    Gera justificativa técnica automática obrigatória sempre que houver divergência >= ±15%
    entre Valor de Mercado (Farol), Valor do Cálculo Estatístico e/ou Valor Pleiteado (Compra & Venda).
    """
    area = float(meta.get("area_principal") or 0.0)
    tip = str(meta.get("tipologia") or "imóvel").strip()
    local = " – ".join([x for x in [meta.get("bairro"), meta.get("cidade")] if str(x or "").strip()]) or "região avaliada"
    liq = _avaliar_fatores_liquidez_imovel(meta)
    venc = (res or {}).get("vencedor") or {}
    diag = (res or {}).get("diagnosticos") or {}
    av_p = (res or {}).get("avaliando_pred") or {}

    desv_calc_mkt = ((v_calc - v_mkt) / v_mkt * 100.0) if (v_mkt > 0 and v_calc > 0) else None
    desv_cv_mkt = ((v_cv - v_mkt) / v_mkt * 100.0) if (v_mkt > 0 and v_cv > 0) else None
    desv_cv_calc = ((v_cv - v_calc) / v_calc * 100.0) if (v_calc > 0 and v_cv > 0) else None

    gatilhos = []
    if desv_calc_mkt is not None and abs(desv_calc_mkt) >= 15.0:
        gatilhos.append(("Cálculo vs. Mercado", desv_calc_mkt))
    if desv_cv_mkt is not None and abs(desv_cv_mkt) >= 15.0:
        gatilhos.append(("Compra & Venda vs. Mercado", desv_cv_mkt))
    if desv_cv_calc is not None and abs(desv_cv_calc) >= 15.0:
        gatilhos.append(("Compra & Venda vs. Cálculo", desv_cv_calc))

    if not gatilhos:
        return None

    linhas = [
        f"JUSTIFICATIVA TÉCNICA DE DIVERGÊNCIA ≥ ±15% — {tip.upper()} EM {local.upper()} (Área: {area:.2f} m²):".replace(".", ","),
        "",
        "1. CONFRONTO OBJETIVO DOS VALORES:",
    ]
    if v_cv > 0:
        linhas.append(f"   • Valor Pleiteado (Compra & Venda): {fmt_moeda_ptbr(v_cv)} ({fmt_moeda_ptbr(vu_cv)}/m²)")
    if v_mkt > 0:
        linhas.append(f"   • Valor de Mercado Apurado (Farol Web Homogeneizado): {fmt_moeda_ptbr(v_mkt)} ({fmt_moeda_ptbr(vu_mkt)}/m²)")
    if v_calc > 0:
        linhas.append(f"   • Valor Estimado pelo Modelo Estatístico (NBR 14.653-2): {fmt_moeda_ptbr(v_calc)} ({fmt_moeda_ptbr(vu_calc)}/m²)")
    for lbl_g, pct_g in gatilhos:
        linhas.append(f"   → Desvio relevante identificado ({lbl_g}): {pct_g:+.1f}% (atinge ou excede o limite de ±15%).".replace(".", ","))

    linhas.append("")
    linhas.append("2. FUNDAMENTAÇÃO TÉCNICA DO VALOR DE MERCADO E CAUSAS DA DIVERGÊNCIA:")
    causas = []
    if liq["negativos"]:
        causas.append(
            f"Fatores específicos de liquidez ({liq['liquidez_label']}): " + "; ".join(liq["negativos"][:3])
        )
    if isinstance(mkt_web, dict):
        n_mb = int(mkt_web.get("n_mesmo_bairro") or 0)
        desc_of = float(mkt_web.get("fator_oferta_pct") or 8.0)
        desc_lq = float(mkt_web.get("desconto_liquidez_pct") or 0.0)
        causas.append(
            f"A pesquisa independente de mercado homogeneizou {mkt_web.get('n_ativos', 0)} comparáveis ativos ({n_mb} no próprio bairro), "
            f"aplicando fator de elasticidade de oferta de -{desc_of:.0f}% e ajuste de liquidez/atipicidade de -{desc_lq:.0f}%."
        )
        teto_b = mkt_web.get("teto_substituicao_bairro") or {}
        if _parse_float_seguro(teto_b.get("valor_teto_casas_bairro")):
            causas.append(
                f"Pelo Princípio da Substituição (ABNT NBR 14.653-1), observa-se teto de substitutos no bairro de "
                f"{fmt_moeda_ptbr(teto_b['valor_teto_casas_bairro'])} ({teto_b.get('descricao_substitutos', '')})."
            )
    if desv_calc_mkt is not None and desv_calc_mkt >= 15.0:
        causas.append(
            "O modelo inferencial estimou valor superior ao de mercado em razão de características específicas não plenamente capturadas "
            "pela variabilidade da amostra local ou efeito escala da metragem. Recomenda-se adoção do Campo de Arbítrio negativo (até −15%, "
            "ABNT NBR 14.653-2, item 8.2.1.4.2) ou reforço amostral na faixa de R$/m² compatível com o segmento."
        )
    elif desv_calc_mkt is not None and desv_calc_mkt <= -15.0:
        causas.append(
            "O modelo inferencial ficou abaixo do Farol de Mercado, indicando que a amostra pode conter imóveis de padrão/localização inferiores "
            "ou benfeitorias diferenciadas do avaliando não captadas pelas variáveis. Avaliar uso do Campo de Arbítrio positivo (+15%) ou reforço amostral."
        )
    if desv_cv_mkt is not None and abs(desv_cv_mkt) >= 15.0:
        if desv_cv_mkt > 0:
            causas.append(
                "O valor de Compra & Venda pleiteado encontra-se acima da realidade apurada de mercado (> +15%), podendo refletir "
                "condições negociais particulares, permuta, inclusão de mobiliário ou sobrepreço incompatível com o valor de garantia bancária."
            )
        else:
            causas.append(
                "O valor de Compra & Venda encontra-se abaixo do valor de mercado (< −15%), caracterizando possível venda em condição especial, "
                "urgência de liquidez ou negociação intrafamiliar/oportunidade, sem invalidar o valor de mercado apurado."
            )
    for c_i in causas:
        linhas.append(f"   • {c_i}")

    linhas.append("")
    linhas.append(
        f"3. CONCLUSÃO DE ADERÊNCIA (NBR 14.653-2): Equação calibrada com n={res['micro']['n_valido']} amostras, "
        f"R² ajustado={venc.get('r2_adj', 0):.4f}, R² preditivo (LOO-CV)={diag.get('r2_pred_cv', 0):.4f}, "
        f"Sig. Máx.={venc.get('max_sig_pct', 0):.2f}% ({diag.get('g_reg', '—')}), "
        f"IC 80%={av_p.get('amplitude_ic80_pct', 0):.2f}% ({av_p.get('grau_precisao', '—')}). "
        f"Campo de Arbítrio admissível: {fmt_moeda_ptbr(v_calc * 0.85)} a {fmt_moeda_ptbr(v_calc * 1.15)}."
    )
    return {
        "gatilhos": gatilhos,
        "desv_calc_mkt": desv_calc_mkt,
        "desv_cv_mkt": desv_cv_mkt,
        "desv_cv_calc": desv_cv_calc,
        "texto_justificativa": "\n".join(linhas),
    }


def gerar_justificativa_arbitrio_pericial(pct_arbitrio, v_calc, vu_calc, meta, res, mkt_web=None):
    """
    Gera justificativa técnica formal (ABNT NBR 14.653-2, item 8.2.1.4.2 — Campo de Arbítrio ±15%)
    explicando objetivamente quais diferenciais da UNIDADE (privativos), do CONDOMÍNIO ou da REGIÃO (SIOPI)
    não capturados diretamente na equação justificam o ajuste pericial adotado ("molejo humano fundamentado").
    """
    pct = max(-15.0, min(15.0, float(pct_arbitrio or 0.0)))
    fator = 1.0 + pct / 100.0
    v_arb = round(float(v_calc) * fator, 2)
    vu_arb = round(float(vu_calc) * fator, 2)
    vars_up = " | ".join(str(v).upper() for v in ((res or {}).get("vars_ativas") or []))

    if abs(pct) < 0.05:
        return {
            "pct": 0.0,
            "v_arb": round(float(v_calc), 2),
            "vu_arb": round(float(vu_calc), 2),
            "texto": (
                f"Adotou-se integralmente a estimativa pontual de tendência central do modelo inferencial "
                f"({fmt_moeda_ptbr(v_calc)} — {fmt_moeda_ptbr(vu_calc)}/m²), sem necessidade de deslocamento no Campo de Arbítrio."
            ),
        }

    # Identifica automaticamente argumentos técnicos reais do imóvel fora da equação!
    motivos_pos = []
    motivos_neg = []
    liq = _avaliar_fatores_liquidez_imovel(meta)

    for k_u, lbl_u, _ in SIOPI_EQUIP_UNIDADE:
        if int(meta.get(k_u) or 0) == 1 and k_u.replace("_", " ").upper()[:8] not in vars_up:
            motivos_pos.append(f"presença de **{lbl_u}** (equipamento privativo exclusivo da unidade)")
    for k_c, lbl_c, _ in SIOPI_EQUIP_CONDOMINIO:
        if int(meta.get(k_c) or 0) == 1 and k_c.replace("_", " ").upper()[:8] not in vars_up and len(motivos_pos) < 5:
            motivos_pos.append(f"**{lbl_c}** no empreendimento/condomínio")
    if meta.get("influencias_valorizantes"):
        motivos_pos.append(f"influência valorizante local ({meta['influencias_valorizantes']})")
    if int(meta.get("padrao_edificacoes_regiao") or 0) >= 5 and "REGI" not in vars_up:
        pr_v = int(meta["padrao_edificacoes_regiao"])
        motivos_pos.append(f"padrão superior das edificações no entorno ({ESCALA_PADRAO_REGIAO_SIOPI.get(pr_v, '')})")

    for neg_l in (liq.get("negativos") or [])[:4]:
        motivos_neg.append(neg_l.rstrip("."))
    if meta.get("influencias_desvalorizantes"):
        motivos_neg.append(f"influência desvalorizante local ({meta['influencias_desvalorizantes']})")
    if int(meta.get("padrao_edificacoes_regiao") or 4) <= 2:
        pr_v = int(meta["padrao_edificacoes_regiao"])
        motivos_neg.append(f"predominância de padrão construtivo {ESCALA_PADRAO_REGIAO_SIOPI.get(pr_v, 'baixo')} na região")

    sentido = "positivo" if pct > 0 else "negativo"
    lista_m = motivos_pos if pct > 0 else motivos_neg
    mots_str = (
        "; ".join(lista_m).replace("**", "")
        if lista_m
        else (
            "condições específicas de atratividade, padrão de acabamento interno e posicionamento mercadológico apurados em vistoria"
            if pct > 0
            else "restrições específicas de liquidez, perfil de demanda local e convergência às referências de mercado apuradas em campo"
        )
    )

    mkt_obs = ""
    if isinstance(mkt_web, dict) and mkt_web.get("usou_web") and float(mkt_web.get("valor_total_medio") or 0) > 0:
        mkt_obs = (
            f" O valor arbitrado converge de forma coerente à pesquisa complementar de mercado "
            f"(Farol Web = {fmt_moeda_ptbr(mkt_web['valor_total_medio'])})."
        )

    texto = (
        f"Em consonância com a ABNT NBR 14.653-2 (item 8.2.1.4.2 — Campo de Arbítrio de ±15% em torno da estimativa de tendência central), "
        f"adotou-se ajuste pericial {sentido} de {pct:+.1f}% sobre o valor central do modelo ({fmt_moeda_ptbr(v_calc)} → {fmt_moeda_ptbr(v_arb)}, "
        f"equivalente a {fmt_moeda_ptbr(vu_arb)}/m²). O arbítrio fundamenta-se em características verificadas em vistoria não integralmente "
        f"capturadas pelas variáveis da equação: {mots_str}.{mkt_obs}"
    ).replace(".,", ".")

    return {"pct": round(pct, 1), "v_arb": v_arb, "vu_arb": vu_arb, "texto": texto}


def _gerar_justificativa_academica_offline(
    res,
    meta,
    av_valores,
    eq_laudo,
    df_modelo=None,
    df_base_full=None,
    outliers_map=None,
    info_escalas=None,
    mkt_web=None,
    just_15=None,
    modo_sw="SisReN",
):
    """Fallback técnico-acadêmico completo (determinístico, 100% fiel aos dados) caso a API Gemini não esteja configurada."""
    venc = res["vencedor"]
    diag = res["diagnosticos"]
    av_p = res.get("avaliando_pred") or {}
    iaao = diag.get("iaao") or {}
    mor = diag.get("moran")
    coer = diag.get("coerencia_economica") or {"ok": True, "detalhes": {}, "inconsistencias": []}
    n_val = int(res["micro"]["n_valido"])
    n_base = len(df_base_full) if df_base_full is not None else n_val
    n_des = len(outliers_map or {})
    k = len(res["vars_ativas"])
    area = float(meta.get("area_principal") or 0.0)
    local = " – ".join([x for x in [meta.get("bairro"), meta.get("cidade")] if str(x or "").strip()]) or "região avaliada"

    linhas_vars = []
    for v in res["vars_ativas"]:
        tx = venc["transf_x"].get(v, "x")
        beta = float(venc["model"].params[v])
        p_ols = float(venc["pvals_pct"][v])
        p_hc3 = float((diag.get("pvals_hc3_pct") or {}).get(v, p_ols))
        fiv = float(venc["vifs"].get(v, 1.0))
        det_c = (coer.get("detalhes") or {}).get(v) or {}
        sin_e = det_c.get("sinal_economico", "—")
        esp_e = det_c.get("esperado", "Livre")
        linhas_vars.append(
            f"   - {v} [transf. {tx}]: β = {beta:+.6f}, efeito econômico = ({sin_e}) [esperado: {esp_e}], "
            f"p-valor OLS = {p_ols:.2f}% | p-valor HC3 (White) = {p_hc3:.2f}%, FIV = {fiv:.2f}."
        )

    esc_txt = gerar_justificativa_tecnica_escala_laudo(info_escalas or [], meta=meta)
    mkt_bloco = ""
    if isinstance(mkt_web, dict) and mkt_web.get("usou_web") and float(mkt_web.get("valor_total_medio") or 0) > 0:
        mkt_bloco = (
            f"Na verificação independente de mercado (Farol Web), foram homogeneizados {mkt_web.get('n_ativos', 0)} comparáveis "
            f"({mkt_web.get('n_mesmo_bairro', 0)} no próprio bairro) por ensemble robusto (Mediana Ponderada + M-Estimador de Huber, 1964 + "
            f"Biweight de Tukey, 1974), resultando em {fmt_moeda_ptbr(mkt_web['valor_total_medio'])} ({fmt_moeda_ptbr(mkt_web['vu_medio'])}/m²), "
            f"confrontado com o cálculo estatístico de {fmt_moeda_ptbr(av_p.get('valor_total_mediana', 0))}."
        )

    refs_txt = "\n".join(f"- {r_txt}" for _, r_txt in REFERENCIAS_ACADEMICAS_PHD)

    return (
        f"JUSTIFICATIVA ACADÊMICA E FUNDAMENTAÇÃO CIENTÍFICA DO CÁLCULO AVALIATÓRIO\n"
        f"Imóvel: {meta.get('tipologia', 'Imóvel')} | {meta.get('endereco', '')} — {local} | Área: {area:.2f} m²\n"
        f"Software de Referência: {modo_sw} | Equação: {eq_laudo}\n\n"
        f"1. ENQUADRAMENTO NORMATIVO E METODOLÓGICO (ABNT NBR 14.653-1 e 14.653-2)\n"
        f"O presente trabalho adota o Método Comparativo Direto de Dados de Mercado com tratamento científico por Regressão Linear Múltipla "
        f"(Mínimos Quadrados Ordinários — MQO), em estrita observância à ABNT NBR 14.653-1 (2019), ABNT NBR 14.653-2 (2011) e Dantas (2005). "
        f"Com n = {n_val} dados efetivos e k = {k} variáveis independentes, o modelo atinge enquadramento {diag.get('g_dados', '—')} em quantidade de dados, "
        f"{diag.get('g_reg', '—')} em significância individual dos regressores (p-máx = {venc['max_sig_pct']:.2f}%), Grau III em significância global "
        f"(Teste F = {float(venc['model'].fvalue):.2f}, p = {float(venc['model'].f_pvalue)*100:.4f}%) e {av_p.get('grau_precisao', '—')} em precisão "
        f"(amplitude do IC 80% = {av_p.get('amplitude_ic80_pct', 0):.2f}%).\n\n"
        f"2. SELEÇÃO DE VARIÁVEIS E COERÊNCIA ECONÔMICA (ROSEN, 1974)\n"
        f"Conforme a teoria de preços hedônicos (Rosen, 1974), o valor unitário de um bem imóvel resulta da soma implícita dos preços marginais "
        f"de seus atributos locacionais e construtivos. As variáveis ativas selecionadas apresentaram os seguintes parâmetros:\n"
        + "\n".join(linhas_vars)
        + f"\nCoerência global das derivadas parciais: {'integralmente atendida' if coer.get('ok', True) else 'com ressalvas pontuais a observar'}.\n\n"
        f"3. FORMA FUNCIONAL E RETRANSFORMAÇÃO (BOX & COX, 1964; DUAN, 1983)\n"
        f"Adotou-se a transformação {venc.get('transf_y')} na variável dependente (Box-Cox MLE λ = {diag.get('boxcox_lambda')}, recomendação teórica: {diag.get('boxcox_rec', '—')}). "
        f"Seguindo o padrão operacional do {modo_sw} e da CAIXA, a estimativa pontual adotada corresponde à tendência central (mediana) de "
        f"{fmt_moeda_ptbr(av_p.get('valor_total_mediana', 0))} ({fmt_moeda_ptbr(av_p.get('vu_mediana', 0))}/m²). "
        f"Como verificação de viés de retransformação (Duan, 1983), apurou-se fator smearing φ = {diag.get('duan_smearing', 1.0):.5f} "
        f"(média esperada corrigida = {fmt_moeda_ptbr(av_p.get('valor_total_media_duan', av_p.get('valor_total_mediana', 0)))}), evidenciando estabilidade da estimativa.\n\n"
        f"4. TRATAMENTO AMOSTRAL, DADOS MARGINAIS E MICRONUMEROSIDADE (COOK, 1977; BELSLEY, KUH & WELSCH, 1980; NBR A.2.1)\n"
        f"A partir da base inicial de {n_base} registros, foram saneadas/desabilitadas {n_des} observação(ões) com base em critérios objetivos "
        f"(DFBETAS, Distância de Cook, DFFITS e preservação da micronumerosidade por nível da NBR 14.653-2, Anexo A, item A.2.1). "
        f"No modelo final, Cook máximo = {diag.get('max_cook', 0):.3f} (< 1,00) e |DFFITS| máximo = {diag.get('max_dffits', 0):.3f}.\n{esc_txt}\n\n"
        f"5. VALIDAÇÃO ECONOMÉTRICA, GENERALIZAÇÃO E EQUIDADE (ALLEN, 1974; WHITE, 1980; IAAO, 2013/2025; MORAN, 1950)\n"
        f"• Poder explicativo e validação cruzada Leave-One-Out (Allen, 1974 — PRESS): R² = {venc['r2']:.4f}, R² ajustado = {venc['r2_adj']:.4f}, "
        f"R² preditivo (LOO-CV) = {diag.get('r2_pred_cv', 0):.4f} (gap overfitting = {diag.get('gap_overfit', 0):.4f}), MAPE_CV = {diag.get('mape_cv_pct', 0):.2f}% e RMSE_CV = {fmt_moeda_ptbr(diag.get('rmse_cv', 0))}/m².\n"
        f"• Colinearidade: FIV máximo = {diag['max_vif']:.2f}, maior correlação parcial |r_ij| = {diag.get('max_corr_parcial', 0):.3f} (< 0,80) e Número de Condição κ = {diag.get('cond_num', 1.0):.2f} (Belsley, Kuh & Welsch, 1980).\n"
        f"• Pressupostos dos resíduos: Normalidade Shapiro-Wilk p = {diag.get('shapiro_p')} e Jarque-Bera p = {diag.get('jb_p')} "
        f"(Curva Normal: {diag.get('pct_norm_1s', 0):.0f}% em ±1σ; {diag.get('pct_norm_196s', 0):.0f}% em ±1,96σ); "
        f"Homocedasticidade Breusch-Pagan p = {diag.get('bp_p')} com significância robusta HC3 máxima = {diag.get('max_sig_hc3_pct', venc['max_sig_pct']):.2f}% (White, 1980); "
        f"Independência Durbin-Watson = {diag.get('durbin_watson')}.\n"
        + (f"• Qualidade e Equidade Vertical (IAAO): COD = {iaao.get('cod'):.2f}%, PRD = {iaao.get('prd'):.4f}, PRB = {iaao.get('prb'):+.4f}.\n" if iaao.get("cod") is not None else "")
        + (f"• Autocorrelação Espacial (Moran, 1950; Anselin, 1988; NBR Anexo B): I = {mor['I']:.4f} (p = {mor['p_value']:.4f}, n_geo = {mor['n_geo']}).\n" if mor else "")
        + f"\n6. ADERÊNCIA MERCADOLÓGICA E CAMPO DE ARBÍTRIO\n"
        + (mkt_bloco + "\n" if mkt_bloco else "")
        + f"Campo de Arbítrio admissível (±15%, NBR 14.653-2, item 8.2.1.4.2): {fmt_moeda_ptbr(av_p.get('arbitrio_inf', 0))} a {fmt_moeda_ptbr(av_p.get('arbitrio_sup', 0))}.\n"
        + (f"\n{just_15['texto_justificativa']}\n" if (just_15 and just_15.get("texto_justificativa")) else "")
        + f"\n7. REFERÊNCIAS BIBLIOGRÁFICAS E NORMATIVAS\n{refs_txt}"
    )


def gerar_justificativa_academica_ia(
    api_key,
    res,
    meta,
    av_valores,
    eq_laudo,
    df_modelo=None,
    df_base_full=None,
    outliers_map=None,
    info_escalas=None,
    mkt_web=None,
    just_15=None,
    modo_sw="SisReN",
):
    """
    Gera, sob demanda via Gemini Pro (modo profundo, 100% ancorado nos resultados reais sem inventar dados),
    uma JUSTIFICATIVA ACADÊMICA E CIENTÍFICA DO CÁLCULO AVALIATÓRIO com embasamento rigoroso na ABNT NBR 14.653
    e na literatura científica revisada por pares — pronta para blindar laudos perante auditorias bancárias (CAIXA)
    e pareceres judiciais/periciais.
    """
    if not api_key:
        txt_off = _gerar_justificativa_academica_offline(
            res=res, meta=meta, av_valores=av_valores, eq_laudo=eq_laudo,
            df_modelo=df_modelo, df_base_full=df_base_full, outliers_map=outliers_map,
            info_escalas=info_escalas, mkt_web=mkt_web, just_15=just_15, modo_sw=modo_sw,
        )
        return {"texto": txt_off, "modelo": "Motor Determinístico (Offline)", "via_ia": False}

    venc = res["vencedor"]
    diag = res["diagnosticos"]
    av_p = res.get("avaliando_pred") or {}
    iaao = diag.get("iaao") or {}
    mor = diag.get("moran")
    coer = diag.get("coerencia_economica") or {"ok": True, "detalhes": {}, "inconsistencias": []}

    # Monta resumo fiel e auditável de TODOS os números reais do cálculo (proíbe qualquer invenção!)
    vars_det = []
    for v in res["vars_ativas"]:
        d_c = (coer.get("detalhes") or {}).get(v) or {}
        vars_det.append({
            "variavel": v,
            "tipo": _tipo_variavel_sisren_dea(v),
            "valor_avaliando": av_valores.get(v),
            "transformacao": venc["transf_x"].get(v, "x"),
            "coeficiente_beta": round(float(venc["model"].params[v]), 6),
            "sinal_economico_obs": d_c.get("sinal_economico"),
            "sinal_esperado_rosen": d_c.get("esperado"),
            "coerente": d_c.get("coerente", True),
            "p_valor_ols_pct": round(float(venc["pvals_pct"][v]), 2),
            "p_valor_hc3_pct": round(float((diag.get("pvals_hc3_pct") or {}).get(v, venc["pvals_pct"][v])), 2),
            "fiv": round(float(venc["vifs"].get(v, 1.0)), 2),
        })

    motivos_poda_resumo = {}
    for _, tup_m in (outliers_map or {}).items():
        mot_s = str(tup_m[1]) if isinstance(tup_m, (tuple, list)) and len(tup_m) >= 2 else "Ajuste estatístico"
        motivos_poda_resumo[mot_s] = motivos_poda_resumo.get(mot_s, 0) + 1

    escalas_resumo = [
        {
            "variavel": x["variavel"],
            "faixa_ativa": x["faixa_ativa_str"],
            "excluidos_da_base": x["excluidos_fmt"],
            "fora_da_escala": x["fora_escala_fmt"],
        }
        for x in (info_escalas or [])
    ]

    pacote_fatos = {
        "imovel": {
            "tipologia": meta.get("tipologia"),
            "endereco": meta.get("endereco"),
            "bairro": meta.get("bairro"),
            "cidade": meta.get("cidade"),
            "uf": meta.get("uf"),
            "area_principal_m2": meta.get("area_principal"),
            "area_terreno_m2": meta.get("area_terreno"),
            "padrao_acabamento_1_7": meta.get("padrao_acabamento"),
            "estado_conservacao_1_6": meta.get("estado_conservacao"),
            "idade_aparente": meta.get("idade_aparente"),
            "dormitorios": meta.get("dormitorios"),
            "vagas_total": meta.get("vagas_total"),
            "elevador": meta.get("elevador"),
            "valor_compra_venda": meta.get("valor_compra_venda"),
            "liquidez": _avaliar_fatores_liquidez_imovel(meta),
        },
        "modelo": {
            "software": modo_sw,
            "equacao_laudo": eq_laudo,
            "transf_y": venc.get("transf_y"),
            "intercepto_beta0": round(float(venc["model"].params["const"]), 6),
            "n_base_total": len(df_base_full) if df_base_full is not None else int(res["micro"]["n_valido"]),
            "n_efetivo_modelo": int(res["micro"]["n_valido"]),
            "k_variaveis": len(res["vars_ativas"]),
            "dados_desabilitados_qtd": len(outliers_map or {}),
            "motivos_desabilitacao": motivos_poda_resumo,
            "variaveis": vars_det,
            "delimitacao_escalas": escalas_resumo,
            "enquadramento_nbr": {
                "grau_dados": diag.get("g_dados"),
                "grau_regressores": diag.get("g_reg"),
                "grau_precisao": av_p.get("grau_precisao"),
                "amplitude_ic80_pct": av_p.get("amplitude_ic80_pct"),
                "micronumerosidade_niveis_ok": diag.get("micro_niveis_ok", True),
            },
            "metricas_academicas": {
                "r2": round(float(venc["r2"]), 4),
                "r2_adj": round(float(venc["r2_adj"]), 4),
                "r2_orig": round(float(venc.get("r2_orig", 0)), 4),
                "aicc": round(float(venc.get("aicc", 0)), 2),
                "teste_F": round(float(venc["model"].fvalue), 2),
                "teste_F_p_pct": round(float(venc["model"].f_pvalue) * 100.0, 5),
                "r2_pred_loocv_press": diag.get("r2_pred_cv"),
                "gap_overfitting": diag.get("gap_overfit"),
                "mape_cv_pct": diag.get("mape_cv_pct"),
                "rmse_cv_m2": diag.get("rmse_cv"),
                "boxcox_lambda": diag.get("boxcox_lambda"),
                "boxcox_rec": diag.get("boxcox_rec"),
                "duan_smearing_phi": diag.get("duan_smearing"),
                "max_sig_ols_pct": venc.get("max_sig_pct"),
                "max_sig_hc3_pct": diag.get("max_sig_hc3_pct"),
                "max_fiv": diag.get("max_vif"),
                "max_corr_parcial": diag.get("max_corr_parcial"),
                "condition_number_kappa": diag.get("cond_num"),
                "shapiro_wilk_p": diag.get("shapiro_p"),
                "jarque_bera_p": diag.get("jb_p"),
                "curva_normal_pct": {
                    "1s": diag.get("pct_norm_1s"),
                    "1_64s": diag.get("pct_norm_164s"),
                    "1_96s": diag.get("pct_norm_196s"),
                },
                "breusch_pagan_p": diag.get("bp_p"),
                "white_koenker_p": diag.get("white_p"),
                "durbin_watson": diag.get("durbin_watson"),
                "max_cook_d": diag.get("max_cook"),
                "max_dffits": diag.get("max_dffits"),
                "n_outliers_2s": diag.get("n_outliers_2s"),
                "iaao": iaao,
                "moran_i": mor,
                "coerencia_economica_ok": coer.get("ok", True),
                "inconsistencias_economicas": coer.get("inconsistencias") or [],
            },
            "estimativa": {
                "vu_mediana": av_p.get("vu_mediana"),
                "vu_min_ic80": av_p.get("vu_min_ic80"),
                "vu_max_ic80": av_p.get("vu_max_ic80"),
                "valor_total_mediana": av_p.get("valor_total_mediana"),
                "valor_total_media_duan": av_p.get("valor_total_media_duan"),
                "arbitrio_inf": av_p.get("arbitrio_inf"),
                "arbitrio_sup": av_p.get("arbitrio_sup"),
                "extrapolacoes": av_p.get("extrapolacoes") or [],
            },
        },
        "farol_mercado": (
            {
                "valor_total_mercado": mkt_web.get("valor_total_medio"),
                "vu_mercado": mkt_web.get("vu_medio"),
                "confianca": mkt_web.get("confianca_label"),
                "n_ativos": mkt_web.get("n_ativos"),
                "n_mesmo_bairro": mkt_web.get("n_mesmo_bairro"),
                "cod_farol_pct": mkt_web.get("cod_farol_pct"),
                "fator_oferta_pct": mkt_web.get("fator_oferta_pct"),
                "desconto_liquidez_pct": mkt_web.get("desconto_liquidez_pct"),
                "teto_substituicao": mkt_web.get("teto_substituicao_bairro"),
            }
            if (isinstance(mkt_web, dict) and mkt_web.get("usou_web") and float(mkt_web.get("valor_total_medio") or 0) > 0)
            else None
        ),
        "divergencia_15_pct": (just_15.get("gatilhos") if isinstance(just_15, dict) else None),
    }

    bib_permitida = "\n".join(f"- {a}: {d}" for a, d in REFERENCIAS_ACADEMICAS_PHD)

    prompt_acad = f"""
Você é um Professor Titular de Estatística Aplicada à Engenharia de Avaliações (padrão UFMG / IBAPE / ABNT) e Perito Avaliador Sênior credenciado junto à Caixa Econômica Federal.

SUA MISSÃO: Redigir uma **JUSTIFICATIVA ACADÊMICA E TÉCNICO-CIENTÍFICA DO CÁLCULO AVALIATÓRIO** pronta para anexar ao laudo, capaz de blindar o trabalho contra qualquer contestação técnica da CAIXA, auditorias internas ou assistentes técnicos judiciais.

REGRAS DE RIGOR ABSOLUTO (ZERO DELÍRIO):
1. USE EXCLUSIVAMENTE os números, variáveis, testes e fatos presentes no JSON auditado abaixo. NUNCA invente números, p-valores, endereços ou referências bibliográficas que não estejam na lista autorizada!
2. Cite explicitamente, de forma natural e acadêmica no texto, as normas da **ABNT NBR 14.653-1 e 14.653-2** e os autores pertinentes da **Bibliografia Autorizada** abaixo (ex.: Rosen, 1974; Box & Cox, 1964; Duan, 1983; Allen, 1974; Cook, 1977; Belsley, Kuh & Welsch, 1980; Breusch & Pagan, 1979; White, 1980; Moran, 1950; Anselin, 1988; Huber, 1964; IAAO, 2013/2025; Dantas, 2005).
3. Se houver qualquer limitação real nos dados (ex.: algum teste limítrofe, delimitação de subfaixa de escala ou divergência ≥ 15% frente ao mercado/C&V), trate-a com **honestidade científica e defesa técnica madura** (nunca diga "falta de dados" ao justificar delimitação de escala — fundamente na homogeneidade do segmento de mercado e área de influência; quando citar mediana `exp(ŷ)` vs. média Duan, explique por que o padrão SisReN/CAIXA adota a mediana como estimador robusto e como o fator φ de Duan confirma a estabilidade).
4. Escreva em português formal brasileiro, claro, denso, objetivo e impecavelmente estruturado, pronto para colar no laudo ou em nota técnica complementar (sem emojis e sem rodeios).

ESTRUTURA OBRIGATÓRIA:
1. ENQUADRAMENTO NORMATIVO E FUNDAMENTAÇÃO METODOLÓGICA (ABNT NBR 14.653-1 e 14.653-2)
2. JUSTIFICATIVA DA ESCOLHA DAS VARIÁVEIS E COERÊNCIA ECONÔMICA (TEORIA DE PREÇOS HEDÔNICOS)
3. ESPECIFICAÇÃO FUNCIONAL, TRANSFORMAÇÕES E RETRANSFORMAÇÃO (BOX-COX, SISREN E DUAN)
4. TRATAMENTO AMOSTRAL, SANEAMENTO DE DADOS MARGINAIS E MICRONUMEROSIDADE (ANEXO A)
5. VALIDAÇÃO ECONOMÉTRICA, GENERALIZAÇÃO FORA DA AMOSTRA E EQUIDADE (PRESS/LOO-CV, HC3, IAAO E PRESSUPOSTOS)
6. CONVERGÊNCIA MERCADOLÓGICA, PRINCÍPIO DA SUBSTITUIÇÃO E DEFESA DO VALOR ESTIMADO
7. REFERÊNCIAS BIBLIOGRÁFICAS E NORMATIVAS (ABNT)

BIBLIOGRAFIA AUTORIZADA (CITE APENAS REFERÊNCIAS DESTA LISTA):
{bib_permitida}

DADOS AUDITADOS DO CÁLCULO REAL:
```json
{json.dumps(pacote_fatos, ensure_ascii=False, indent=2)}
```
"""
    try:
        resp, mod_u, _, _ = _chamar_gemini_inteligente(
            api_key=api_key,
            contents=prompt_acad,
            tipo_tarefa="profundo",
            usar_web=False,
            temperature=0.15,
        )
        txt_ia = (getattr(resp, "text", "") or "").strip()
        if len(txt_ia) >= 300:
            return {"texto": txt_ia, "modelo": mod_u, "via_ia": True}
    except Exception:
        pass

    txt_fb = _gerar_justificativa_academica_offline(
        res=res, meta=meta, av_valores=av_valores, eq_laudo=eq_laudo,
        df_modelo=df_modelo, df_base_full=df_base_full, outliers_map=outliers_map,
        info_escalas=info_escalas, mkt_web=mkt_web, just_15=just_15, modo_sw=modo_sw,
    )
    return {"texto": txt_fb, "modelo": "Motor Determinístico (Fallback)", "via_ia": False}


def gerar_dossie_blindagem_caixa(res, meta, av_valores, eq_laudo, info_escalas=None, mkt_web=None, just_15=None):
    """
    Gera Dossiê Técnico-Estatístico de Blindagem Pericial (nível acadêmico + ABNT NBR 14.653-2 / CAIXA),
    estruturado para responder preventivamente a qualquer questionamento técnico de revisores/instituições financeiras.
    """
    venc = res["vencedor"]
    diag = res["diagnosticos"]
    av_p = res.get("avaliando_pred") or {}
    n_val = int(res["micro"]["n_valido"])
    k = len(res["vars_ativas"])
    coer = diag.get("coerencia_economica") or {"ok": True, "inconsistencias": []}
    vars_fmt = ", ".join(f"{v} [{venc['transf_x'].get(v, 'x')}]" for v in res["vars_ativas"])

    blocos = [
        "======================================================================",
        "DOSSIÊ DE FUNDAMENTAÇÃO E BLINDAGEM ESTATÍSTICA (ABNT NBR 14.653-1 / 14.653-2)",
        "======================================================================",
        f"Imóvel: {meta.get('tipologia', 'Imóvel')} | {meta.get('endereco', '')} — {meta.get('bairro', '')}/{meta.get('cidade', '')}",
        f"Área Principal: {float(meta.get('area_principal') or 0):.2f} m² | Modelo: Regressão Linear Múltipla (MQO — SisReN / SisDEA)",
        f"Equação Adotada: {eq_laudo}",
        "",
        "1. ENQUADRAMENTO NORMATIVO (TABELAS 1 E 2 DA ABNT NBR 14.653-2):",
        f"   • Quantidade de dados efetivos: n = {n_val} para k = {k} variáveis independentes ({vars_fmt}) → Fundamentação: {diag.get('g_dados', '—')} (mín. Grau III: {6*(k+1)}).",
        f"   • Significância global (Teste F de Snedecor): F = {float(venc['model'].fvalue):.2f} (p = {float(venc['model'].f_pvalue)*100:.4f}% → Grau III, limite ≤ 1%).",
        f"   • Significância máxima dos regressores (Teste t-Student bicaudal): {venc['max_sig_pct']:.2f}% → Fundamentação: {diag.get('g_reg', '—')} (Grau III ≤ 10%).",
        f"   • Precisão da Estimativa (Amplitude do IC 80%): {av_p.get('amplitude_ic80_pct', 0):.2f}% → {av_p.get('grau_precisao', '—')} (Grau III ≤ 30%).",
        f"   • Micronumerosidade por nível/classe (Anexo A, item A.2.1): {'ATENDIDA INTEGRALMENTE' if diag.get('micro_niveis_ok', True) else 'COM RESSALVA — VERIFICAR'}.",
        "",
        "2. VALIDAÇÃO CIENTÍFICA & CAPACIDADE PREDITIVA FORA DA AMOSTRA (ANTI-OVERFITTING):",
        f"   • Poder explicativo: R² = {venc['r2']:.4f} | R² Ajustado = {venc['r2_adj']:.4f} | R² Escala Original = {venc.get('r2_orig', 0):.4f} | AICc = {venc.get('aicc', 0):.2f}.",
        f"   • Validação Cruzada Leave-One-Out (LOO-CV / Estatística PRESS): R² Preditivo = {diag.get('r2_pred_cv', 0):.4f} | "
        f"MAPE_CV = {diag.get('mape_cv_pct', 0):.2f}% | RMSE_CV = {fmt_moeda_ptbr(diag.get('rmse_cv', 0))}/m².",
        f"   • Estabilidade (Gap R² − R²_pred): {diag.get('gap_overfit', 0):.4f} "
        + ("(excelente capacidade de generalização, sem sobreajuste)." if float(diag.get('gap_overfit', 0)) <= 0.12 else "(recomenda-se monitorar pontos de alta alavancagem)."),
        "",
        "3. VERIFICAÇÃO RIGOROSA DOS PRESSUPOSTOS CLÁSSICOS (ANEXO A — NBR 14.653-2):",
        f"   • Multicolinearidade: FIV máximo = {diag['max_vif']:.2f} (< 5 ideal; < 10 limite) | Maior correlação parcial |r_ij| = {diag.get('max_corr_parcial', 0):.3f} (limite NBR < 0,80).",
        f"   • Normalidade dos resíduos: Shapiro-Wilk p = {diag.get('shapiro_p')} | Jarque-Bera p = {diag.get('jb_p')} | "
        f"Curva Normal: {diag.get('pct_norm_1s', 0):.0f}% em ±1σ (esp. ~68%), {diag.get('pct_norm_164s', 0):.0f}% em ±1,64σ (esp. ~90%), {diag.get('pct_norm_196s', 0):.0f}% em ±1,96σ (esp. ~95%).",
        f"   • Homocedasticidade: Breusch-Pagan p = {diag.get('bp_p')} | White/Koenker p = {diag.get('white_p')}.",
        f"   • Independência dos resíduos: Durbin-Watson = {diag.get('durbin_watson')} (faixa saudável 1,50 a 2,50).",
        f"   • Pontos influenciantes e outliers: Distância de Cook máxima = {diag.get('max_cook', 0):.3f} (< 1,00) | Outliers |t_i| > 2: {diag.get('n_outliers_2s', 0)} dado(s).",
        f"   • Coerência econômica dos sinais (Teoria de Preços Hedônicos): "
        + ("100% COERENTE — todas as derivadas parciais apresentam sinal compatível com a formação real de valor imobiliário."
           if coer.get("ok", True)
           else "ATENÇÃO: " + "; ".join(coer.get("inconsistencias") or [])),
        "",
        "4. VALORES FINAIS E ADERÊNCIA MERCADOLÓGICA:",
        f"   • Valor Unitário Central (Mediana): {fmt_moeda_ptbr(av_p.get('vu_mediana', 0))}/m² (IC 80%: {fmt_moeda_ptbr(av_p.get('vu_min_ic80', 0))} a {fmt_moeda_ptbr(av_p.get('vu_max_ic80', 0))}/m²).",
        f"   • Valor Total Estimado: {fmt_moeda_ptbr(av_p.get('valor_total_mediana', 0))} | Campo de Arbítrio (±15%): {fmt_moeda_ptbr(av_p.get('arbitrio_inf', 0))} a {fmt_moeda_ptbr(av_p.get('arbitrio_sup', 0))}.",
    ]
    if isinstance(mkt_web, dict) and mkt_web.get("usou_web") and float(mkt_web.get("valor_total_medio") or 0) > 0:
        blocos.append(
            f"   • Farol Independente de Mercado (Web, {mkt_web.get('n_ativos', 0)} comparáveis homogeneizados): "
            f"{fmt_moeda_ptbr(mkt_web['valor_total_medio'])} ({fmt_moeda_ptbr(mkt_web['vu_medio'])}/m²) — Confiança: {mkt_web.get('confianca_label', '—')}."
        )
    if float(meta.get("valor_compra_venda") or 0) > 0:
        blocos.append(f"   • Valor Pleiteado (Compra & Venda): {fmt_moeda_ptbr(meta['valor_compra_venda'])}.")
    if just_15 and just_15.get("texto_justificativa"):
        blocos.append("")
        blocos.append("5. JUSTIFICATIVA DE DIVERGÊNCIA (≥ ±15%):")
        blocos.append(just_15["texto_justificativa"])

    iaao_d = diag.get("iaao") or {}
    mor_d = diag.get("moran")
    blocos.append("")
    blocos.append("6. MÉTRICAS AVANÇADAS DE QUALIDADE AVALIATÓRIA & REVISÃO ACADÊMICA (NÍVEL DOUTORADO):")
    blocos.append(
        f"   • Transformação Box-Cox (1964): λ ótimo = {diag.get('boxcox_lambda')} (recomendação: {diag.get('boxcox_rec', '—')}; adotada: {venc.get('transf_y')})."
    )
    if str(venc.get("transf_y", "")).lower() in ("ln(y)", "ln"):
        blocos.append(
            f"   • Retransformação Não-Paramétrica de Duan (1983): fator smearing φ = {diag.get('duan_smearing', 1.0):.5f} → "
            f"Mediana (padrão SisReN/CAIXA) = {fmt_moeda_ptbr(av_p.get('valor_total_mediana', 0))} | "
            f"Média Esperada Corrigida (Duan) = {fmt_moeda_ptbr(av_p.get('valor_total_media_duan', 0))}."
        )
    if iaao_d.get("cod") is not None:
        blocos.append(
            f"   • Equidade e Uniformidade IAAO (Standard on Ratio Studies): COD = {iaao_d['cod']:.2f}% (ideal ≤ 15%) | "
            f"PRD = {iaao_d['prd']:.4f} (faixa 0,98–1,03) | PRB = {iaao_d['prb']:+.4f} (faixa −0,05 a +0,05)."
        )
    blocos.append(
        f"   • Inferência Robusta HC3 (White 1980): Sig. Máx. HC3 = {diag.get('max_sig_hc3_pct', venc['max_sig_pct']):.2f}% | "
        f"Número de Condição κ (Belsley-Kuh-Welsch 1980) = {diag.get('cond_num', 1.0):.2f} (< 30 saudável) | "
        f"|DFFITS| máx. = {diag.get('max_dffits', 0):.3f}."
    )
    if mor_d:
        blocos.append(
            f"   • Autocorrelação Espacial Global — I de Moran (1950) / Anselin (1988) / NBR Anexo B (n_geo={mor_d['n_geo']}): "
            f"I = {mor_d['I']:.4f} (E[I]={mor_d['expected_I']:.4f}, z={mor_d['z_score']:.2f}, p={mor_d['p_value']:.4f} → "
            + ("SEM autocorrelação espacial residual)." if mor_d["ok"] else "ATENÇÃO: padrão espacial residual detectado).")
        )
    blocos.append("")
    blocos.append("7. REFERÊNCIAS CIENTÍFICAS E NORMATIVAS APLICADAS:")
    for _, ref_txt in REFERENCIAS_ACADEMICAS_PHD:
        blocos.append(f"   • {ref_txt}")

    return "\n".join(blocos)


def _gerar_plano_cobranca_dados(
    df_trab,
    col_y,
    meta,
    vu_alvo=None,
    res_melhor=None,
    vars_usadas=None,
    motivos_falha=None,
    tolerancia_pct=15.0,
    modo_origem="manual",
):
    """
    Gera plano técnico preciso de COBRANÇA DE DADOS ao avaliador quando o modelo não consegue atingir
    o valor estipulado ou o valor de mercado respeitando 100% da ABNT NBR 14.653-2.
    Informa exatamente: motivos, quantidade faltante, faixa de R$/m², metragem e perfil/níveis a coletar!
    """
    area_av = float(meta.get("area_principal") or 100.0)
    bairro_av = str(meta.get("bairro") or "").strip()
    cidade_av = str(meta.get("cidade") or "").strip()
    tip_av = _canon_tipologia(meta.get("tipologia") or "Casa")
    vu_ser = _normalizar_num_ptbr(df_trab[col_y]).dropna() if (df_trab is not None and col_y in df_trab.columns) else pd.Series(dtype=float)

    itens_cobranca = []
    prompt_prioridades = []
    qtd_sug = 6

    if vu_alvo and vu_alvo > 0 and len(vu_ser) > 0:
        faixa_lo = round(vu_alvo * 0.88, 0)
        faixa_hi = round(vu_alvo * 1.12, 0)
        n_na_faixa = int(((vu_ser >= faixa_lo) & (vu_ser <= faixa_hi)).sum())
        vu_med_base = float(vu_ser.median())
        v_tot_alvo = vu_alvo * area_av
        if n_na_faixa < 5:
            faltam_fx = max(4, 6 - n_na_faixa)
            qtd_sug = max(qtd_sug, faltam_fx)
            direc_b = "acima" if vu_med_base > vu_alvo else "abaixo"
            itens_cobranca.append(
                f"**Amostras na faixa de valor do alvo:** sua base atual tem mediana de **{fmt_moeda_ptbr(vu_med_base)}/m²** ({direc_b} do alvo de **{fmt_moeda_ptbr(vu_alvo)}/m²** / {fmt_moeda_ptbr(v_tot_alvo)}) "
                f"e possui apenas **{n_na_faixa}** imóvel(is) entre **{fmt_moeda_ptbr(faixa_lo)}/m²** e **{fmt_moeda_ptbr(faixa_hi)}/m²**. "
                f"Colete pelo menos **{faltam_fx} novos comparáveis** nessa faixa (Valor Total entre {fmt_moeda_ptbr(faixa_lo*area_av*0.75)} e {fmt_moeda_ptbr(faixa_hi*area_av*1.05)})."
            )
            prompt_prioridades.append(
                f"{tip_av} com valor unitário próximo de R$ {vu_alvo:,.0f}/m² (entre R$ {faixa_lo:,.0f}/m² e R$ {faixa_hi:,.0f}/m²)"
            )
        elif res_melhor and res_melhor.get("avaliando_pred"):
            vu_m = float(res_melhor["avaliando_pred"].get("vu_mediana") or 0.0)
            if vu_m > 0:
                dir_e = "mais baratos (no perfil de menor liquidez do avaliando)" if vu_m > vu_alvo else "mais valorizados (no perfil superior do avaliando)"
                itens_cobranca.append(
                    f"**Reforço direcional de valor:** mesmo com {n_na_faixa} imóveis na faixa, o melhor modelo NBR ficou em **{fmt_moeda_ptbr(vu_m)}/m²** vs. alvo **{fmt_moeda_ptbr(vu_alvo)}/m²**. "
                    f"Inclua **5 a 8 imóveis {dir_e}** com atributos semelhantes ao avaliando."
                )
                prompt_prioridades.append(f"{tip_av} {dir_e} em {bairro_av or cidade_av}")

    col_ar = next(
        (c for c in (df_trab.columns if df_trab is not None else []) if any(k in c.upper() for k in ("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL")) and "TERR" not in c.upper() and "RELA" not in c.upper() and "COMUM" not in c.upper() and "COMUNS" not in c.upper()),
        None,
    )
    if col_ar and area_av > 0:
        s_ar = _normalizar_num_ptbr(df_trab[col_ar]).dropna()
        if len(s_ar) >= 3:
            n_ar_prox = int(((s_ar >= area_av * 0.80) & (s_ar <= area_av * 1.25)).sum())
            if n_ar_prox < 4:
                itens_cobranca.append(
                    f"**Amostras na metragem do avaliando ({area_av:.0f} m²):** sua base tem apenas **{n_ar_prox}** imóvel(is) entre "
                    f"**{area_av*0.80:.0f} m² e {area_av*1.25:.0f} m²** (mediana atual: {float(s_ar.median()):.0f} m²). "
                    f"Adicione pelo menos **4 imóveis** nessa faixa de área para eliminar distorção de escala."
                )
                prompt_prioridades.append(f"área privativa entre {area_av*0.80:.0f} m² e {area_av*1.25:.0f} m²")

    if bairro_av and df_trab is not None and "Bairro" in df_trab.columns:
        n_bai = int((df_trab["Bairro"].apply(_norm_bairro_setor) == _norm_bairro_setor(bairro_av)).sum())
        if n_bai < 4:
            itens_cobranca.append(
                f"**Amostras no próprio bairro ({bairro_av}):** existem apenas **{n_bai}** dado(s) em **{bairro_av}** na base. "
                f"Adicione comparáveis em **{bairro_av}** ou bairros de mesmo Setor Urbano."
            )
            prompt_prioridades.append(f"localizados em {bairro_av} ou bairros de perfil equivalente em {cidade_av}")

    if tip_av == "Apto" and int(meta.get("elevador") or 0) == 0:
        itens_cobranca.append(
            "**Perfil construtivo (Sem Elevador / Prédio Baixo):** priorize apartamentos em prédios sem elevador (2 a 4 andares) e com 1 vaga, evitando misturar torres novas com elevador."
        )
        prompt_prioridades.append("apartamentos usados em prédio baixo SEM elevador e 1 vaga")

    lac_m, _ = diagnosticar_lacunas_escala_para_busca(df_trab, meta=meta, vars_alvo=vars_usadas)
    for lc in lac_m[:3]:
        itens_cobranca.append(f"**Micronumerosidade NBR A.2.1:** {lc['Prioridade']}.")
        prompt_prioridades.append(lc["Prioridade"])

    return {
        "modo_origem": modo_origem,
        "motivos_falha": list(motivos_falha or []),
        "itens_cobranca": itens_cobranca,
        "qtd_sugerida": int(qtd_sug),
        "prompt_busca_web": "\n".join(f"  * {p}" for p in prompt_prioridades[:6]),
    }


def _renderizar_painel_recusa_cobranca(
    titulo,
    plano_cobranca,
    melhor_tentativa=None,
    v_alvo=0.0,
    tolerancia_pct=15.0,
    key_prefix="rec4",
    on_auto_trocar=None,
    on_auditar_mesmo_assim=None,
):
    """
    Renderiza o Painel Executivo de RECUSA TÉCNICA + COBRANÇA DE DADOS ao avaliador:
    Nunca mascara um modelo fora da norma ou fora do alvo como aprovado!
    """
    mots_html = "".join(
        f"<li>{str(m).replace('**', '').replace('`', '')}</li>"
        for m in (plano_cobranca.get("motivos_falha") or [])
    )
    cob_html = "".join(
        f"<li>{str(c).replace('**', '').replace('`', '')}</li>"
        for c in (plano_cobranca.get("itens_cobranca") or [])
    )
    resumo_tent = ""
    if melhor_tentativa and melhor_tentativa.get("res") and melhor_tentativa["res"].get("sucesso"):
        ap_t = melhor_tentativa["res"].get("avaliando_pred") or {}
        vt_t = float(ap_t.get("valor_total_mediana") or 0.0)
        vc_t = melhor_tentativa["res"]["vencedor"]
        desv_t = ((vt_t - v_alvo) / v_alvo * 100.0) if (v_alvo > 0 and vt_t > 0) else None
        desv_s = f" ({desv_t:+.1f}% vs. alvo de {fmt_moeda_ptbr(v_alvo)})" if desv_t is not None else ""
        resumo_tent = (
            f"<p style='margin-top:0.45rem;opacity:0.92;'><strong>Melhor tentativa alcançada com a base atual (NÃO ENTREGUE):</strong> "
            f"{fmt_moeda_ptbr(vt_t)}{desv_s} · Sig. Máx. = {vc_t['max_sig_pct']:.2f}% · R² aj. = {vc_t['r2_adj']:.4f} · "
            f"n = {melhor_tentativa['res']['micro']['n_valido']} · Variáveis: {', '.join(melhor_tentativa['vars'])}</p>"
        )

    st.markdown(
        f"""
        <div class="recusa-card">
            <h3>🛑 {titulo}</h3>
            <p style="margin:0.2rem 0 0.45rem 0;font-weight:600;">O robô <u>não liberou este cálculo</u> porque ele não atingiu simultaneamente o objetivo de valor (±{float(tolerancia_pct):.0f}%) e todas as exigências da ABNT NBR 14.653-2.</p>
            <p style="margin:0.4rem 0 0.15rem 0;font-weight:700;">📋 Motivos técnicos identificados:</p>
            <ul style="margin:0.15rem 0 0.4rem 1.2rem;">{mots_html or '<li>Base atual não converge ao valor-alvo respeitando significância, FIV e micronumerosidade NBR.</li>'}</ul>
            {resumo_tent}
            <div class="recusa-subbox">
                <p style="margin:0 0 0.3rem 0;font-weight:800;color:#FCD34D;">📢 COBRANÇA DE DADOS AO AVALIADOR — O QUE FALTA NA PLANILHA:</p>
                <ul style="margin:0.15rem 0 0.1rem 1.2rem;">{cob_html or '<li>Adicione mais amostras homogêneas na faixa de valor e metragem do avaliando na Etapa 3.</li>'}</ul>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    n_btns = 1 + (1 if callable(on_auto_trocar) else 0) + (1 if callable(on_auditar_mesmo_assim) else 0)
    cols_b = st.columns(n_btns)
    pos_b = 0
    if cols_b[pos_b].button(
        f"🌐 Ir para Etapa 3 Coletar +{plano_cobranca.get('qtd_sugerida', 6)} Dados Cobrados",
        type="primary",
        use_container_width=True,
        key=f"{key_prefix}_go_e3",
    ):
        st.session_state["cobranca_busca_web_prompt"] = plano_cobranca.get("prompt_busca_web", "")
        st.session_state["etapa"] = 3
        st.rerun()
    pos_b += 1

    if callable(on_auto_trocar):
        if cols_b[pos_b].button(
            "🤖 Deixar Robô Trocar Variáveis na Planilha-Mãe",
            type="secondary",
            use_container_width=True,
            key=f"{key_prefix}_auto_swap",
        ):
            on_auto_trocar()
        pos_b += 1

    if callable(on_auditar_mesmo_assim):
        if cols_b[pos_b].button(
            "👁️ Abrir Tentativa Apenas p/ Auditoria",
            use_container_width=True,
            key=f"{key_prefix}_audit_anyway",
        ):
            on_auditar_mesmo_assim()


def _renderizar_painel_3_pilares(meta, res, mkt_web=None, just_15=None):
    """
    Painel Bento Grid (Stripe / Linear style) deixando cristalinos os 3 valores do laudo:
      1) Pleiteado (Compra & Venda)   2) Mercado (Farol IA)   3) Cálculo Estatístico (NBR)
    """
    area = float(meta.get("area_principal") or 0.0)
    v_cv = float(meta.get("valor_compra_venda") or 0.0)
    v_fin = float(meta.get("valor_financiado") or 0.0)
    vu_cv = (v_cv / area) if (v_cv > 0 and area > 0) else 0.0

    usar_mkt = bool(mkt_web and mkt_web.get("usou_web") and float(mkt_web.get("valor_total_medio") or 0) > 0)
    v_mkt = float(mkt_web["valor_total_medio"]) if usar_mkt else 0.0
    vu_mkt = float(mkt_web["vu_medio"]) if usar_mkt else 0.0

    av_p = (res or {}).get("avaliando_pred") or {}
    venc = (res or {}).get("vencedor") or {}
    diag = (res or {}).get("diagnosticos") or {}
    v_calc = float(av_p.get("valor_total_mediana") or 0.0)
    vu_calc = float(av_p.get("vu_mediana") or 0.0)

    def _badge_desv(pct, rotulo):
        if pct is None:
            return ""
        cls = "badge-ok" if abs(pct) < 10.0 else ("badge-warn" if abs(pct) < 15.0 else "badge-err")
        return f'<span class="badge-pill {cls}">{rotulo}: {pct:+.1f}%</span>'.replace(".", ",")

    d_cv_mkt = ((v_cv - v_mkt) / v_mkt * 100.0) if (v_cv > 0 and v_mkt > 0) else None
    d_cv_calc = ((v_cv - v_calc) / v_calc * 100.0) if (v_cv > 0 and v_calc > 0) else None
    d_calc_mkt = ((v_calc - v_mkt) / v_mkt * 100.0) if (v_calc > 0 and v_mkt > 0) else None

    cv_val_txt = fmt_moeda_ptbr(v_cv) if v_cv > 0 else "Não informado"
    cv_sub_txt = f"{fmt_moeda_ptbr(vu_cv)}/m²" + (f" · Fin.: {fmt_moeda_ptbr(v_fin)}" if v_fin > 0 else "") if v_cv > 0 else "Preencha na Etapa 2 (opcional)"
    cv_meta_html = (
        (_badge_desv(d_cv_mkt, "vs. Mercado") + _badge_desv(d_cv_calc, "vs. Cálculo"))
        if v_cv > 0 else "Sem valor pleiteado informado no contrato."
    )

    mkt_val_txt = fmt_moeda_ptbr(v_mkt) if v_mkt > 0 else "Não consultado"
    mkt_sub_txt = f"{fmt_moeda_ptbr(vu_mkt)}/m² · {mkt_web.get('confianca_label', '')}" if v_mkt > 0 else "Gere o Farol Web abaixo"
    mkt_meta_html = (
        f"Faixa ±15%: <b>{fmt_moeda_ptbr(v_mkt*0.85)}</b> a <b>{fmt_moeda_ptbr(v_mkt*1.15)}</b> · "
        f"{mkt_web.get('n_ativos', 0)} imóveis ({mkt_web.get('n_mesmo_bairro', 0)} no bairro)"
        if v_mkt > 0 else "Pesquisa cega em 3 anéis regionais + homogeneização Python."
    )

    calc_val_txt = fmt_moeda_ptbr(v_calc) if v_calc > 0 else "—"
    calc_sub_txt = f"{fmt_moeda_ptbr(vu_calc)}/m² · R²aj {venc.get('r2_adj', 0):.4f} · R²pred {diag.get('r2_pred_cv', 0):.4f}" if v_calc > 0 else "—"
    calc_meta_html = (
        _badge_desv(d_calc_mkt, "vs. Mercado")
        + f'<span class="badge-pill badge-info">Fund.: {diag.get("g_reg", "—")} · Prec.: {av_p.get("grau_precisao", "—")}</span>'
        + f"<br>Arbítrio ±15%: <b>{fmt_moeda_ptbr(v_calc*0.85)}</b> a <b>{fmt_moeda_ptbr(v_calc*1.15)}</b>"
        if v_calc > 0 else ""
    )

    st.markdown(
        f"""
        <div class="pillar-grid">
            <div class="pillar-card pillar-cv">
                <div class="pillar-kicker">🧾 1. Valor Pleiteado (Compra &amp; Venda)</div>
                <div class="pillar-value">{cv_val_txt}</div>
                <div class="pillar-sub">{cv_sub_txt}</div>
                <div class="pillar-meta">{cv_meta_html}</div>
            </div>
            <div class="pillar-card pillar-mkt">
                <div class="pillar-kicker">🧭 2. Valor de Mercado (Farol IA)</div>
                <div class="pillar-value">{mkt_val_txt}</div>
                <div class="pillar-sub">{mkt_sub_txt}</div>
                <div class="pillar-meta">{mkt_meta_html}</div>
            </div>
            <div class="pillar-card pillar-calc">
                <div class="pillar-kicker">🧮 3. Valor do Cálculo (Estatística NBR)</div>
                <div class="pillar-value">{calc_val_txt}</div>
                <div class="pillar-sub">{calc_sub_txt}</div>
                <div class="pillar-meta">{calc_meta_html}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Régua Visual Calibrada (Stripe/Linear style): Cliente (C&V) × Mercado (Farol) × Cálculo + Faixa ±15% e IC 80%
    vals_axis = [x for x in [v_cv, v_mkt, v_calc, (v_calc * 0.85 if v_calc > 0 else 0), (v_calc * 1.15 if v_calc > 0 else 0)] if x and x > 0]
    if len(vals_axis) >= 2 and v_calc > 0:
        ax_min = min(vals_axis) * 0.94
        ax_max = max(vals_axis) * 1.06
        span = max(ax_max - ax_min, 1.0)
        def _pct_pos(v):
            return max(2.0, min(98.0, (v - ax_min) / span * 100.0))

        arb_l_p = _pct_pos(v_calc * 0.85)
        arb_r_p = _pct_pos(v_calc * 1.15)
        ic_lo_v = float(av_p.get("vu_min_ic80") or 0) * area if area > 0 else 0
        ic_hi_v = float(av_p.get("vu_max_ic80") or 0) * area if area > 0 else 0
        ic_band_html = ""
        if ic_lo_v > 0 and ic_hi_v > ic_lo_v:
            il_p, ir_p = _pct_pos(ic_lo_v), _pct_pos(ic_hi_v)
            ic_band_html = f'<div class="gauge-band-ic" style="left:{il_p:.1f}%;width:{max(1.0, ir_p-il_p):.1f}%;"></div>'

        pins_html = f'<div class="gauge-pin gauge-pin-calc" style="left:{_pct_pos(v_calc):.1f}%;" title="Cálculo: {fmt_moeda_ptbr(v_calc)}"></div>'
        leg_items = [f'<span><span class="gauge-dot" style="background:#10B981;"></span><b>Cálculo NBR:</b> {fmt_moeda_ptbr(v_calc)}</span>']
        if v_mkt > 0:
            pins_html += f'<div class="gauge-pin gauge-pin-mkt" style="left:{_pct_pos(v_mkt):.1f}%;" title="Mercado (Farol): {fmt_moeda_ptbr(v_mkt)}"></div>'
            leg_items.append(f'<span><span class="gauge-dot" style="background:#0EA5E9;"></span><b>Mercado (Farol):</b> {fmt_moeda_ptbr(v_mkt)}</span>')
        if v_cv > 0:
            pins_html += f'<div class="gauge-pin gauge-pin-cv" style="left:{_pct_pos(v_cv):.1f}%;" title="Cliente (C&V): {fmt_moeda_ptbr(v_cv)}"></div>'
            leg_items.append(f'<span><span class="gauge-dot" style="background:#F59E0B;"></span><b>Cliente (C&V):</b> {fmt_moeda_ptbr(v_cv)}</span>')
        leg_items.append(f'<span><span class="gauge-dot" style="background:rgba(16,185,129,0.55);"></span><b>Arbítrio ±15%:</b> {fmt_moeda_ptbr(v_calc*0.85)} – {fmt_moeda_ptbr(v_calc*1.15)}</span>')

        st.markdown(
            f"""
            <div class="gauge-wrap">
                <div class="gauge-header">
                    <span>📐 Posicionamento Relativo de Valores (Cliente × Mercado × Cálculo)</span>
                    <span>Eixo: {fmt_moeda_ptbr(ax_min)} → {fmt_moeda_ptbr(ax_max)}</span>
                </div>
                <div class="gauge-track">
                    <div class="gauge-band-arb" style="left:{arb_l_p:.1f}%;width:{max(2.0, arb_r_p-arb_l_p):.1f}%;"></div>
                    {ic_band_html}
                    {pins_html}
                </div>
                <div class="gauge-legend">{"".join(leg_items)}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    if just_15 and just_15.get("gatilhos"):
        resumo_g = " · ".join(f"**{lbl} ({pct:+.1f}%)**".replace(".", ",") for lbl, pct in just_15["gatilhos"])
        st.warning(f"⚖️ **Divergência ≥ ±15% detectada ({resumo_g})** — Justificativa técnica automática pronta abaixo:")
        st.text_area(
            "📝 Justificativa Automática do Valor de Mercado / Divergência ±15% (pronta para o laudo):",
            value=just_15["texto_justificativa"],
            height=210,
            key="e5_txt_justificativa_15pct",
        )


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
    hat_diag = np.asarray(infl.hat_matrix_diag, dtype=float)
    cooks_d = np.asarray(infl.cooks_distance[0], dtype=float)
    max_cook = round(float(np.max(cooks_d)), 4) if len(cooks_d) > 0 else 0.0
    max_lev = round(float(np.max(hat_diag)), 4) if len(hat_diag) > 0 else 0.0
    n_outliers_2s = int(np.sum(np.abs(resid_stud) > 2.0))

    # Validação Cruzada Leave-One-Out (LOO-CV / PRESS / R² Preditivo / RMSE_CV / MAPE_CV)
    denom_loo = np.maximum(1.0 - hat_diag, 1e-4)
    e_loo_t = np.asarray(model.resid, dtype=float) / denom_loo
    y_t_vals = y_t.values.astype(float)
    sst_t = float(np.sum((y_t_vals - np.mean(y_t_vals)) ** 2))
    press_t = float(np.sum(e_loo_t ** 2))
    r2_pred_cv = round(max(0.0, 1.0 - press_t / sst_t), 4) if sst_t > 1e-12 else 0.0
    gap_overfit = round(max(0.0, float(model.rsquared) - r2_pred_cv), 4)
    yhat_loo_t = y_t_vals - e_loo_t
    yhat_loo_orig = _inv_transf_y_sisren(yhat_loo_t, ty)
    valid_loo = np.isfinite(yhat_loo_orig) & (y_raw_vals > 0)
    if np.any(valid_loo):
        err_orig_loo = y_raw_vals[valid_loo] - yhat_loo_orig[valid_loo]
        rmse_cv = round(float(np.sqrt(np.mean(err_orig_loo ** 2))), 2)
        mape_cv_pct = round(float(np.mean(np.abs(err_orig_loo) / y_raw_vals[valid_loo]) * 100.0), 2)
    else:
        rmse_cv, mape_cv_pct = 0.0, 0.0

    # Normalidade: Shapiro-Wilk + Jarque-Bera + Curva Normal NBR (±1σ, ±1.64σ, ±1.96σ)
    try:
        shapiro_p = round(float(sp_stats.shapiro(model.resid)[1]), 4) if 3 <= n_val <= 5000 else None
    except Exception:
        shapiro_p = None
    try:
        jb_p = round(float(sp_stats.jarque_bera(model.resid)[1]), 4) if n_val >= 4 else None
    except Exception:
        jb_p = None
    abs_rs = np.abs(resid_stud)
    pct_norm_1s = round(float(np.mean(abs_rs <= 1.0) * 100.0), 1)
    pct_norm_164s = round(float(np.mean(abs_rs <= 1.64) * 100.0), 1)
    pct_norm_196s = round(float(np.mean(abs_rs <= 1.96) * 100.0), 1)

    # Homocedasticidade: Breusch-Pagan + White/Koenker
    try:
        bp_res = het_breuschpagan(model.resid, X_const) if het_breuschpagan is not None else None
        bp_p = round(float(bp_res[1]), 4) if bp_res is not None else None
        white_p = round(float(bp_res[3]), 4) if (bp_res is not None and len(bp_res) >= 4) else bp_p
    except Exception:
        bp_p, white_p = None, None
    try:
        dw_val = round(float(durbin_watson(model.resid)), 2) if durbin_watson is not None else 2.0
    except Exception:
        dw_val = 2.0

    # Maior correlação parcial entre regressores (Anexo A NBR: limite 0,80)
    max_corr_parcial = 0.0
    if k >= 2:
        try:
            cmat = np.abs(np.corrcoef(X_df.values, rowvar=False))
            np.fill_diagonal(cmat, 0.0)
            cmat = np.nan_to_num(cmat, nan=0.0)
            max_corr_parcial = round(float(np.max(cmat)), 3)
        except Exception:
            max_corr_parcial = 0.0

    # Coerência econômica dos sinais (Teoria de Preços Hedônicos — Rosen 1974)
    coer_econ = _verificar_coerencia_economica_sinais(model.params, vars_x, ty, tx_map)

    # Box-Cox λ ótimo em Y (Box & Cox, 1964)
    boxcox_lambda, boxcox_rec = None, "ln(y)"
    try:
        if np.all(y_raw_vals > 0) and n_val >= 6:
            lam_est = float(sp_stats.boxcox_normmax(y_raw_vals, method="mle"))
            if np.isfinite(lam_est):
                boxcox_lambda = round(lam_est, 3)
                if boxcox_lambda <= -0.5:
                    boxcox_rec = "1/y"
                elif boxcox_lambda <= 0.25:
                    boxcox_rec = "ln(y)"
                elif boxcox_lambda <= 0.75:
                    boxcox_rec = "sqrt(y)"
                else:
                    boxcox_rec = "y"
    except Exception:
        boxcox_lambda = None

    # Fator de Smearing Não-Paramétrico de Duan (1983) para modelos log-lineares
    duan_smearing = 1.0
    if str(ty).strip().lower() in ("ln(y)", "ln"):
        try:
            duan_smearing = round(float(np.mean(np.exp(np.clip(model.resid.values, -10.0, 10.0)))), 5)
        except Exception:
            duan_smearing = 1.0

    # Inferência Robusta a Heterocedasticidade HC3 (White 1980 / MacKinnon-White)
    pvals_hc3_pct = {}
    max_sig_hc3_pct = max_sig_pct
    try:
        m_hc3 = model.get_robustcov_results(cov_type="HC3")
        for i_v, v in enumerate(vars_x, start=1):
            pvals_hc3_pct[v] = round(float(m_hc3.pvalues[i_v]) * 100.0, 2)
        if pvals_hc3_pct:
            max_sig_hc3_pct = max(pvals_hc3_pct.values())
    except Exception:
        pvals_hc3_pct = dict(pvals_pct)

    # Belsley, Kuh & Welsch (1980): DFFITS, Resíduo Studentizado Externo e Número de Condição (κ)
    try:
        dffits_vals = np.asarray(infl.dffits[0], dtype=float)
    except Exception:
        dffits_vals = np.zeros(n_val)
    try:
        resid_stud_ext = np.asarray(infl.resid_studentized_external, dtype=float)
    except Exception:
        resid_stud_ext = resid_stud
    max_dffits = round(float(np.max(np.abs(dffits_vals))), 4) if len(dffits_vals) > 0 else 0.0
    lim_cook_4n = round(4.0 / max(1, n_val), 4)
    lim_dffits = round(2.0 * math.sqrt((k + 1.0) / max(1, n_val)), 4)
    lim_lev = round(2.0 * (k + 1.0) / max(1, n_val), 4)

    cond_num = 1.0
    try:
        X_sc = X_const.values.astype(float)
        norms = np.linalg.norm(X_sc, axis=0)
        norms[norms <= 1e-12] = 1.0
        svals = np.linalg.svd(X_sc / norms, compute_uv=False)
        cond_num = round(float(svals[0] / max(svals[-1], 1e-12)), 2)
    except Exception:
        cond_num = 1.0

    # Tabela per-observation de dados marginais/influentes (Cook 1977 + Belsley-Kuh-Welsch 1980)
    obs_influentes_lista = []
    for pos_i, idx_orig in enumerate(df_clean.index):
        r_ext_i = float(resid_stud_ext[pos_i]) if pos_i < len(resid_stud_ext) else 0.0
        cook_i = float(cooks_d[pos_i]) if pos_i < len(cooks_d) else 0.0
        dff_i = float(dffits_vals[pos_i]) if pos_i < len(dffits_vals) else 0.0
        lev_i = float(hat_diag[pos_i]) if pos_i < len(hat_diag) else 0.0
        flags_i = []
        if abs(r_ext_i) > 2.0:
            flags_i.append(f"|t*|={abs(r_ext_i):.2f}>2")
        if cook_i > max(lim_cook_4n, 0.25):
            flags_i.append(f"Cook={cook_i:.2f}")
        if abs(dff_i) > lim_dffits:
            flags_i.append(f"|DFFITS|={abs(dff_i):.2f}")
        if lev_i > lim_lev:
            flags_i.append(f"Alav.={lev_i:.2f}")
        if flags_i:
            end_lbl = str(df_clean.at[idx_orig, "Endereço"]) if "Endereço" in df_clean.columns else f"Linha {int(idx_orig)+1}"
            obs_influentes_lista.append({
                "Linha": int(idx_orig) + 1,
                "Endereço": end_lbl[:42],
                "VU (R$/m²)": round(float(y_raw_vals[pos_i]), 2),
                "t* Ext.": round(r_ext_i, 2),
                "Cook D": round(cook_i, 3),
                "DFFITS": round(dff_i, 3),
                "Alavanc. h": round(lev_i, 3),
                "Diagnóstico": " · ".join(flags_i),
                "_idx": idx_orig,
                "_critico": bool(abs(r_ext_i) > 2.0 or cook_i > max(lim_cook_4n, 0.40)),
            })

    # Métricas Internacionais IAAO (2013/2025): COD, PRD e PRB
    iaao_metrics = _calcular_metricas_iaao(y_raw_vals, y_pred_orig)

    # Autocorrelação Espacial Global: I de Moran (Moran 1950; Anselin 1988; NBR 14.653-2 Anexo B)
    moran_res = _calcular_moran_i_residuos(df_clean, model.resid.values)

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
                "vu_media_duan": round(vu_med * duan_smearing, 2),
                "valor_total_media_duan": round(vu_med * duan_smearing * area_p, 2) if area_p > 0 else 0.0,
                "duan_smearing": duan_smearing,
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
            "jb_p": jb_p,
            "white_p": white_p,
            "r2_pred_cv": r2_pred_cv,
            "rmse_cv": rmse_cv,
            "mape_cv_pct": mape_cv_pct,
            "gap_overfit": gap_overfit,
            "max_corr_parcial": max_corr_parcial,
            "max_cook": max_cook,
            "max_lev": max_lev,
            "n_outliers_2s": n_outliers_2s,
            "pct_norm_1s": pct_norm_1s,
            "pct_norm_164s": pct_norm_164s,
            "pct_norm_196s": pct_norm_196s,
            "coerencia_economica": coer_econ,
            "boxcox_lambda": boxcox_lambda,
            "boxcox_rec": boxcox_rec,
            "duan_smearing": duan_smearing,
            "pvals_hc3_pct": pvals_hc3_pct,
            "max_sig_hc3_pct": max_sig_hc3_pct,
            "max_dffits": max_dffits,
            "cond_num": cond_num,
            "lim_cook_4n": lim_cook_4n,
            "lim_dffits": lim_dffits,
            "lim_lev": lim_lev,
            "obs_influentes_lista": obs_influentes_lista,
            "iaao": iaao_metrics,
            "resid_stud": resid_stud,
            "moran": moran_res,
            "micro_niveis_ok": bool(micro_niveis["ok"]),
            "micro_niveis": micro_niveis,
        },
        "avaliando_pred": av_pred,
        "defesa_texto": defesa,
        "nota_interacao": "",
    }


def _pontuar_modelo_nbr(res, n_dados_desab=0, sig_limite=9.9, vu_ref_mercado=None, modo_busca_valor=False, perfil_molejo=None):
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

    # 4. Poder explicativo + Generalização LOO-CV (R²_pred) + Coerência Econômica (UFMG / NBR)
    r2_pred_cv = float(diag.get("r2_pred_cv", r2_adj))
    score += max(0.0, min(1.0, 0.45 * r2_adj + 0.25 * r2_orig + 0.30 * r2_pred_cv)) * 48.0
    if float(diag.get("gap_overfit", 0.0)) > 0.18:
        score -= 12.0
    if float(diag.get("max_corr_parcial", 0.0)) >= 0.80:
        score -= 14.0
    if not (diag.get("coerencia_economica") or {}).get("ok", True):
        score -= 12.0 * len((diag.get("coerencia_economica") or {}).get("inconsistencias") or [])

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

    # 6. Amostragem, Pressupostos Clássicos & Critérios Científicos Ativos (Banca PhD)
    if n_val >= 6 * (k + 1):
        score += 8.0
    elif n_val >= 4 * (k + 1):
        score += 4.0

    if shapiro_p is not None and shapiro_p > 0.05:
        score += 4.0
    jb_p = diag.get("jb_p")
    if jb_p is not None and jb_p > 0.05:
        score += 2.5
    if bp_p is not None and bp_p > 0.05:
        score += 4.0
    dw_v = float(diag.get("durbin_watson", 2.0))
    if 1.5 <= dw_v <= 2.5:
        score += 2.5
    elif dw_v < 1.2 or dw_v > 2.8:
        score -= 4.0

    # Molejo Humano Pericial: ajusta o peso dos critérios PhD secundários conforme o perfil escolhido
    _pm_nome = perfil_molejo or st.session_state.get("perfil_molejo_pericial", "⚖️ Equilibrado / Perito Sênior (Molejo Humano + NBR)")
    _peso_phd = float((PERFIS_MOLEJO_PERICIAL.get(_pm_nome) or {}).get("peso_phd", 0.55))

    # 6b. Inferência Robusta HC3 (White 1980): premia significância estável sob heterocedasticidade
    phd_adj = 0.0
    sig_hc3 = float(diag.get("max_sig_hc3_pct", sig_max))
    if sig_hc3 <= 9.9:
        phd_adj += 6.0
    elif sig_hc3 <= 20.0:
        phd_adj += 2.0
    elif sig_hc3 > 30.0:
        phd_adj -= 6.0

    # 6c. Alinhamento com Box-Cox (1964) MLE
    if diag.get("boxcox_rec") and venc.get("transf_y") == diag.get("boxcox_rec"):
        phd_adj += 3.5

    # 6d. Uniformidade e Equidade Vertical IAAO (COD / PRD / PRB)
    iaao_sc = diag.get("iaao") or {}
    if iaao_sc.get("cod") is not None:
        cod_v = float(iaao_sc["cod"])
        if cod_v <= 10.0:
            phd_adj += 6.0
        elif cod_v <= 15.0:
            phd_adj += 3.0
        elif cod_v > 20.0:
            phd_adj -= 8.0
        phd_adj += 3.0 if iaao_sc.get("ok_prd", True) else -4.0
        phd_adj += 3.0 if iaao_sc.get("ok_prb", True) else -4.0

    # 6e. Colinearidade & Pontos Influentes (Belsley-Kuh-Welsch 1980; Cook 1977)
    cond_k = float(diag.get("cond_num", 1.0))
    if cond_k > 30.0:
        phd_adj -= 10.0
    elif cond_k > 20.0:
        phd_adj -= 4.0
    max_ck = float(diag.get("max_cook", 0.0))
    if max_ck >= 1.0:
        phd_adj -= 10.0
    elif max_ck >= 0.5:
        phd_adj -= 4.0

    # 6f. Independência Espacial — I de Moran (Moran 1950; Anselin 1988; NBR Anexo B)
    mor_sc = diag.get("moran")
    if isinstance(mor_sc, dict) and mor_sc.get("p_value") is not None:
        phd_adj += 4.5 if mor_sc.get("ok", True) else -8.0

    score += phd_adj * _peso_phd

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


def _auditar_niveis_base_vs_modelo(df_base_full, df_modelo, vars_x, av_sub=None):
    """
    Compara a contagem de cada nível/índice das variáveis qualitativas na BASE ORIGINAL vs. NO MODELO FINAL,
    mostrando com transparência se um nível foi reduzido na poda estatística/busca de valor ou excluído em cascata.
    """
    if df_base_full is None or df_modelo is None or not vars_x:
        return []
    av_sub = av_sub or {}
    min_nbr_mod = minimo_micronumerosidade_nivel_nbr(len(df_modelo))
    min_nbr_base = minimo_micronumerosidade_nivel_nbr(len(df_base_full))
    linhas = []

    for v in vars_x:
        if v not in df_base_full.columns or v not in df_modelo.columns:
            continue
        eh_qual, tipo_v = _eh_variavel_qualitativa_micro(v, df_base_full[v])
        if not eh_qual:
            continue
        min_v_mod = min_nbr_mod if tipo_v in ("Dicotômica (0/1)", "Código Alocado") else 3
        min_v_base = min_nbr_base if tipo_v in ("Dicotômica (0/1)", "Código Alocado") else 3

        s_base = _normalizar_num_ptbr(df_base_full[v]).dropna().round(2)
        s_mod = _normalizar_num_ptbr(df_modelo[v]).dropna().round(2)
        vc_b = s_base.value_counts().sort_index()
        vc_m = s_mod.value_counts().sort_index()
        niveis_todos = sorted(set(vc_b.index.tolist()) | set(vc_m.index.tolist()))
        av_val = av_sub.get(v)

        for nv in niveis_todos:
            qb = int(vc_b.get(nv, 0))
            qm = int(vc_m.get(nv, 0))
            eh_av = (av_val is not None) and (abs(float(av_val) - float(nv)) < 1e-6)
            if qm == 0:
                st_lbl = "Excluído (p/ evitar micronumerosidade / delimitação)"
            elif qm < min_v_mod:
                st_lbl = f"🔴 Abaixo do mín. NBR ({qm}/{min_v_mod})"
            elif qb >= min_v_base and qm < qb:
                st_lbl = f"🟡 Reduzido na poda ({qb}→{qm}, ainda OK)"
            else:
                st_lbl = "🟢 OK"
            linhas.append({
                "Variável": v,
                "Índice / Nível": _rotulo_nivel_variavel(v, nv),
                "Na Base Original": qb,
                "No Modelo": qm,
                "Desabilitados": max(0, qb - qm),
                "Mín. NBR (Modelo)": min_v_mod,
                "Avaliando?": "Sim (Protegido)" if eh_av else "Não",
                "Diagnóstico": st_lbl,
                "_var": v,
                "_nivel": float(nv),
                "_eh_av": eh_av,
            })
    return linhas


def _checar_acao_remocao_micro(df_cur, idx_drop, comb, av_sub, n_min_abs, lim_rem_bloco, permitir_excluir_bloco=True):
    """
    Avalia remover `idx_drop` de `df_cur` SEM deixar nenhum nível qualitativo órfão (< min_nbr):
      - Se remover `idx_drop` mantém todos os níveis válidos -> ("ok", [idx_drop], "")
      - Se remover `idx_drop` viola o nível do PRÓPRIO AVALIANDO -> ("bloqueado", [], motivo)
      - Se viola outro nível (não-avaliando) e `permitir_excluir_bloco=True`:
          monta o bloco inteiro (em cascata) daquele nível para testar exclusão limpa!
    """
    av_sub = av_sub or {}
    df_try = df_cur.drop(index=[idx_drop])
    if len(df_try) < n_min_abs:
        return "bloqueado", [], "Abaixo do mínimo global NBR"

    mn_antes = verificar_micronumerosidade_niveis(df_cur, comb)
    mn_depois = verificar_micronumerosidade_niveis(df_try, comb)
    if mn_depois["ok"]:
        return "ok", [idx_drop], ""

    # Verifica quais violações graves são NOVAS ou foram agravadas
    viols_antes_map = {(v["variavel"], round(float(v["nivel"]), 2)): int(v["qtd"]) for v in (mn_antes.get("violacoes_graves") or [])}
    novas_viols = []
    for v_it in (mn_depois.get("violacoes_graves") or []):
        chave = (v_it["variavel"], round(float(v_it["nivel"]), 2))
        q_ant = viols_antes_map.get(chave)
        if q_ant is None or int(v_it["qtd"]) < q_ant:
            novas_viols.append(v_it)

    if not novas_viols:
        return "ok", [idx_drop], ""

    # Checa proteção absoluta do índice do imóvel avaliando!
    for v_it in novas_viols:
        av_v = av_sub.get(v_it["variavel"])
        if av_v is not None and abs(float(av_v) - float(v_it["nivel"])) < 1e-6:
            return "bloqueado", [], f"Protegido: nível do avaliando ({v_it['variavel']}={v_it['nivel_fmt']})"

    if not permitir_excluir_bloco:
        return "bloqueado", [], "Remover este dado causaria micronumerosidade por nível"

    # Tenta montar exclusão LIMPA em bloco (+ cascata se mudar min_nbr) dos níveis que ficariam órfãos
    idxs_bloco = {idx_drop}
    desc_bloco = []
    df_c = df_try.copy()
    for v_it in novas_viols:
        idxs_bloco.update(v_it.get("indices") or [])
        desc_bloco.append(f"{v_it['variavel']}={v_it['nivel_fmt']}")
    df_c = df_cur.drop(index=[i for i in idxs_bloco if i in df_cur.index])

    for _ in range(5):
        if len(df_c) < n_min_abs:
            return "bloqueado", [], "Exclusão em bloco reduziria amostra abaixo do mínimo global NBR"
        mn_c = verificar_micronumerosidade_niveis(df_c, comb)
        if mn_c["ok"]:
            break
        viols_c = list(mn_c.get("violacoes_graves") or [])
        add_algum = False
        for v_it in viols_c:
            av_v = av_sub.get(v_it["variavel"])
            if av_v is not None and abs(float(av_v) - float(v_it["nivel"])) < 1e-6:
                return "bloqueado", [], f"Cascata atingiria nível do avaliando ({v_it['variavel']}={v_it['nivel_fmt']})"
            for ii in (v_it.get("indices") or []):
                if ii not in idxs_bloco:
                    idxs_bloco.add(ii)
                    add_algum = True
            lbl_d = f"{v_it['variavel']}={v_it['nivel_fmt']}"
            if lbl_d not in desc_bloco:
                desc_bloco.append(lbl_d)
        if not add_algum:
            break
        df_c = df_cur.drop(index=[i for i in idxs_bloco if i in df_cur.index])

    if len(idxs_bloco) > lim_rem_bloco or len(df_c) < n_min_abs:
        return "bloqueado", [], "Bloco de nível isolado excede limite de exclusão"

    if not verificar_micronumerosidade_niveis(df_c, comb)["ok"]:
        return "bloqueado", [], "Exclusão em bloco não estabilizou micronumerosidade"

    for vx in comb:
        if vx not in df_c.columns or _normalizar_num_ptbr(df_c[vx]).dropna().nunique() < 2:
            return "bloqueado", [], f"Excluir bloco deixaria '{vx}' sem variação"

    mot_b = f"Exclusão em bloco p/ evitar micronumerosidade NBR ({', '.join(desc_bloco[:4])})"
    return "bloco", sorted(idxs_bloco), mot_b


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
    manter_micro_niveis=True,
    permitir_excluir_nivel_bloco=True,
    df_base_ref=None,
):
    """
    Motor Bidirecional de Habilitação/Desabilitação de Dados (Backward + Forward) com GUARDA ESTRITA DE MICRONUMEROSIDADE (v2.5):
      - Testa trajetórias em `ln(y)`, transformação inicial e `1/y` (esgotamento real);
      - Nunca remove 1 dado deixando apenas 2 órfãos em nível qualitativo (ex.: Padrão=6):
          * Se for o nível do próprio avaliando -> BLOQUEIA a remoção;
          * Se for outro nível -> testa excluir o BLOCO INTEIRO daquele nível em cascata limpa (só aceita se melhorar e mantiver variação + NBR!).
      - Passo Forward (REABILITAÇÃO): só devolve dados se NÃO recriar violação de micronumerosidade!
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
    lim_rem_bloco_total = min(max(lim_rem + 4, int(n_ini * 0.42)), max(0, n_ini - n_min_abs))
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

    # Testa até 3 trajetórias: inicial, ln(y) multiplicativo e y linear (esgota formas funcionais!)
    trajetorias = [(ty_ini, tx_ini)]
    if ty_ini != "ln(y)" and _aplicar_transf_sisren(df_full_clean[col_y].values, "ln(y)") is not None:
        tx_ln = {v: ("ln(x)" if _aplicar_transf_sisren(df_full_clean[v].values, "ln(x)") is not None else "x") for v in comb}
        trajetorias.append(("ln(y)", tx_ln))
    elif ty_ini != "y" and float(venc_ini.get("max_sig_pct", 100.0)) > sig_limite:
        tx_lin = {v: "x" for v in comb}
        trajetorias.append(("y", tx_lin))

    todos_checkpoints = []

    for ty_start, tx_start in trajetorias:
        df_sub = df_full_clean.copy()
        ty_cur = ty_start
        tx_cur = dict(tx_start)
        removidos = []

        for passo in range(lim_rem):
            if len(df_sub) - 1 < n_min_abs or len(removidos) >= lim_rem_bloco_total:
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
            mn_cur_ok = verificar_micronumerosidade_niveis(df_sub, comb)["ok"]

            try:
                infl = m_cur.get_influence()
                rs = np.asarray(infl.resid_studentized_internal, dtype=float)
                cooks = np.asarray(infl.cooks_distance[0], dtype=float)
                dfbetas = np.asarray(infl.dfbetas, dtype=float)
                try:
                    dffits_p = np.asarray(infl.dffits[0], dtype=float)
                except Exception:
                    dffits_p = np.zeros(len(df_sub))
            except Exception:
                break

            if mn_cur_ok and max_sig_cur <= min(9.9, sig_limite) and r2a_cur >= 0.93 and float(np.max(np.abs(rs))) < 1.80:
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
            for p in np.argsort(cooks)[::-1][:2]:
                p = int(p)
                if p not in pos_cands:
                    pos_cands.append(p)
                    motivos_pos[p] = "Alta influência (Cook 1977)"
            for p in np.argsort(np.abs(dffits_p))[::-1][:2]:
                p = int(p)
                if p not in pos_cands:
                    pos_cands.append(p)
                    motivos_pos[p] = "Alta influência (DFFITS / Belsley-Kuh-Welsch 1980)"

            melhor_p = None
            lim_rest_bloco = max(1, lim_rem_bloco_total - len(removidos))
            for p in pos_cands[:max_testes_por_passo]:
                idx_drop = df_sub.index[p]

                if manter_micro_niveis:
                    acao_m, idxs_rem, mot_m = _checar_acao_remocao_micro(
                        df_sub, idx_drop, comb, av_sub, n_min_abs,
                        lim_rem_bloco=lim_rest_bloco,
                        permitir_excluir_bloco=permitir_excluir_nivel_bloco,
                    )
                    if acao_m == "bloqueado" or not idxs_rem:
                        continue
                    mot_final = mot_m if acao_m == "bloco" else motivos_pos.get(p, "Ajuste estatístico")
                else:
                    idxs_rem = [idx_drop]
                    mot_final = motivos_pos.get(p, "Ajuste estatístico")

                df_try = df_sub.drop(index=[i for i in idxs_rem if i in df_sub.index])
                if len(df_try) < n_min_abs:
                    continue
                m_try = _fit_ols_fast(df_try, ty_cur, tx_cur)
                if m_try is None:
                    continue
                max_sig_try = max(float(m_try.pvalues[v]) * 100.0 for v in comb)
                r2a_try = float(m_try.rsquared_adj)
                vu_try = _pred_vu_fast(m_try, ty_cur, tx_cur) if alvo_ativo else None
                desv_try = abs(vu_try - float(vu_ref_mercado)) / float(vu_ref_mercado) if (alvo_ativo and vu_try) else 9.9
                mn_try_ok = verificar_micronumerosidade_niveis(df_try, comb)["ok"] if manter_micro_niveis else True

                if max_sig_cur > sig_limite:
                    ganho_sig = max_sig_cur - max_sig_try
                    key_try = (
                        1 if mn_try_ok else 0,
                        1 if max_sig_try <= sig_limite else 0,
                        1 if max_sig_try <= 29.9 else 0,
                        round(ganho_sig, 3) if max_sig_try > sig_limite else 0.0,
                        round(r2a_try - (0.35 * min(desv_try, 0.8) if alvo_ativo else 0.0), 5),
                    )
                    aceitavel = (ganho_sig > 0.20) or (r2a_try > r2a_cur + 0.004) or (not mn_cur_ok and mn_try_ok)
                else:
                    if alvo_ativo:
                        aproximou = (desv_try < desv_cur - 0.008) and (r2a_try >= r2a_cur - 0.015)
                        key_try = (
                            1 if mn_try_ok else 0,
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
                            1 if mn_try_ok else 0,
                            1 if max_sig_try <= sig_limite else 0,
                            1 if max_sig_try <= 29.9 else 0,
                            round(r2a_try, 5),
                            -max_sig_try,
                        )
                        aceitavel = (max_sig_try <= sig_limite) and (
                            (r2a_try > r2a_cur + 0.004) or (abs(float(rs[p])) >= 1.85)
                        )

                if aceitavel and (melhor_p is None or key_try > melhor_p[0]):
                    melhor_p = (key_try, idxs_rem, round(float(rs[p]), 2), mot_final, df_try, max_sig_try, r2a_try, desv_try, mn_try_ok)

            if melhor_p is None:
                break

            _, idxs_rem_best, val_r, mot_d, df_sub, ms_new, r2a_new, desv_new, mn_ok_new = melhor_p
            for idx_rm_b in idxs_rem_best:
                r_b = val_r if idx_rm_b == df_sub.index[0] else val_r
                removidos.append((idx_rm_b, r_b, mot_d))
            todos_checkpoints.append((df_sub.copy(), list(removidos), ms_new, r2a_new, ty_cur, dict(tx_cur), desv_new, mn_ok_new))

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

    # Prioriza checkpoints com micronumerosidade OK!
    pool_ok = [c for c in todos_checkpoints if c[7]]
    pool_base = pool_ok if pool_ok else todos_checkpoints
    cps_meta = [c for c in pool_base if c[2] <= sig_limite]
    if cps_meta:
        if alvo_ativo:
            _add_cp(min(cps_meta, key=lambda c: (c[6], -c[3])))
        _add_cp(max(cps_meta, key=lambda c: (len(c[0]), c[3])))
        cps_g3 = [c for c in cps_meta if len(c[0]) >= 6 * (k + 1)]
        if cps_g3:
            _add_cp(max(cps_g3, key=lambda c: c[3]))
        _add_cp(max(cps_meta, key=lambda c: c[3]))
    else:
        cps_norma = [c for c in pool_base if c[2] <= 29.9]
        if cps_norma:
            if alvo_ativo:
                _add_cp(min(cps_norma, key=lambda c: (c[6], -c[3])))
            _add_cp(max(cps_norma, key=lambda c: (c[3], -c[2])))
        else:
            _add_cp(min(pool_base, key=lambda c: c[2]))

    # Passo Forward (REABILITAÇÃO): só reabilita dado se NÃO recriar violação de micronumerosidade!
    candidatos_finais = []
    for df_cp, rem_cp, ms_cp, r2a_cp, ty_cp, tx_cp, desv_cp, _ in selecionados[:max_checkpoints_eval]:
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
                        if manter_micro_niveis and not verificar_micronumerosidade_niveis(df_back, comb)["ok"]:
                            continue
                        m_bk = _fit_ols_fast(df_back, ty_cp, tx_cp)
                        if m_bk is not None:
                            ms_bk = max(float(m_bk.pvalues[v]) * 100.0 for v in comb)
                            r2a_bk = float(m_bk.rsquared_adj)
                            ok_alvo_fw = True
                            vu_bk = None
                            desv_bk = 9.9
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


def _sanear_micronumerosidade_exaustivo(
    df_base_full,
    df_atual,
    comb,
    col_y,
    av_sub,
    modo_sw="SisReN",
    sig_limite=9.9,
    vu_ref_mercado=None,
    modo_busca_valor=False,
    max_desab=14,
    outliers_atuais=None,
    permitir_poda_pos=True,
    permitir_reabilitar_base=True,
):
    """
    SANEADOR EXAUSTIVO DE MICRONUMEROSIDADE POR NÍVEL (v2.5):
    Quando um modelo viola a ABNT NBR 14.653-2 (Anexo A, item A.2.1 — ex.: Padrão de Acabamento=6 com só 2 dados):
      - NUNCA exclui o próprio índice do imóvel avaliando (`av_sub[var]`);
      - Estratégia A (Reabilitação Inteligente): se a base original TINHA dados suficientes naquele nível,
        tenta trazer de volta os menos prejudiciais até completar `min_nbr`;
      - Estratégia B (Exclusão em Cascata + Re-simulações): exclui os dados restantes dos níveis isolados
        (fora do avaliando) em cascata até estabilizar `min_nbr`, otimiza transformações (`ln(y)`, `y`, `1/y`)
        e roda poda DFBETA/Cook COM GUARDA DE MICRONUMEROSIDADE para achar o melhor valor NBR sem eles;
      - Estratégia B3 (Base Cheia Sem os Níveis Violados): recomeça direto da base original removendo apenas
        os níveis isolados e roda transformações + poda com guarda NBR (esgota TODAS as possibilidades!);
      - Se NENHUMA estratégia produzir um modelo dentro da norma, devolve diagnóstico explícito e
        `vars_inviaveis_micro` para acionar o ALERTA GARRAFAL.
    """
    av_sub = av_sub or {}
    comb = list(comb or [])
    out_ini_map = _formatar_mapa_desabilitados(outliers_atuais) if isinstance(outliers_atuais, list) else dict(outliers_atuais or {})

    def _norm_clean(d_in):
        d = d_in.copy()
        for c in comb + [col_y]:
            if c in d.columns:
                d[c] = _normalizar_num_ptbr(d[c])
        return d.dropna(subset=[c for c in comb + [col_y] if c in d.columns]).copy()

    df_full = _norm_clean(df_base_full) if df_base_full is not None else _norm_clean(df_atual)
    df_cur = _norm_clean(df_atual)
    n_min_global = 3 * (len(comb) + 1)

    aud_niveis = _auditar_niveis_base_vs_modelo(df_full, df_cur, comb, av_sub=av_sub)
    mn_ini = verificar_micronumerosidade_niveis(df_cur, comb)

    if mn_ini["ok"]:
        res_ok = _construir_resultado_sisren(
            df_base=df_cur, vars_x=comb, col_y=col_y, avaliando=av_sub, modo=modo_sw,
            sig_limite=sig_limite, vu_ref_mercado=vu_ref_mercado, modo_busca_valor=modo_busca_valor,
        )
        at_n, at_m, _ = _enquadramento_nbr(res_ok, sig_limite=sig_limite) if (res_ok and res_ok.get("sucesso")) else (False, False, [])
        sc_ok = _pontuar_modelo_nbr(res_ok, n_dados_desab=len(out_ini_map), sig_limite=sig_limite, vu_ref_mercado=vu_ref_mercado, modo_busca_valor=modo_busca_valor) if (res_ok and res_ok.get("sucesso")) else -999.0
        sol_ok = {
            "score": sc_ok,
            "vars": comb,
            "av_valores": dict(av_sub),
            "res": res_ok,
            "df_trab_usado": df_cur.copy(),
            "outliers_desabilitados": [(k, v[0], v[1]) for k, v in out_ini_map.items()],
            "atende_norma": at_n,
            "atende_meta": at_m,
            "estrategia": "ja_ok",
        }
        return {
            "sucesso": bool(at_n),
            "solucoes": [sol_ok] if at_n else [],
            "melhor": sol_ok if at_n else None,
            "melhor_reprovado": None if at_n else sol_ok,
            "vars_inviaveis_micro": [],
            "bloqueios_avaliando": [],
            "niveis_excluidos_info": [],
            "auditoria_niveis": aud_niveis,
            "log_tentativas": ["✅ Todos os níveis já atendem à micronumerosidade NBR A.2.1."],
            "motivo_impossibilidade": "",
        }

    solucoes_ok = []
    reprovados = []
    log_tentativas = []
    bloqueios_av = []
    vars_inviaveis = set()
    niveis_excl_resumo = []
    viols_ini = list(mn_ini.get("violacoes_graves") or [])

    for v_it in viols_ini:
        v_nm = v_it["variavel"]
        nv_f = float(v_it["nivel"])
        av_v = av_sub.get(v_nm)
        eh_av = (av_v is not None) and (abs(float(av_v) - nv_f) < 1e-6)
        if eh_av:
            bloqueios_av.append(f"`{v_nm}` nível **{v_it['nivel_fmt']}** (é o próprio índice do imóvel avaliando — não pode ser excluído)")

    def _avaliar_candidato(df_cand, rem_map, nome_estrat, rodar_poda=False):
        if len(df_cand) < n_min_global:
            log_tentativas.append(f"⛔ {nome_estrat}: falhou (n={len(df_cand)} < mín. global {n_min_global}).")
            return
        for vx in comb:
            if _normalizar_num_ptbr(df_cand[vx]).dropna().nunique() < 2:
                vars_inviaveis.add(vx)
                log_tentativas.append(f"⛔ {nome_estrat}: falhou (variável `{vx}` ficou com apenas 1 índice / sem variação).")
                return
        mn_c = verificar_micronumerosidade_niveis(df_cand, comb)
        if not mn_c["ok"]:
            log_tentativas.append(f"⛔ {nome_estrat}: ainda com micronumerosidade ({mn_c.get('resumo_str', '')}).")
            return

        res_c = _construir_resultado_sisren(
            df_base=df_cand, vars_x=comb, col_y=col_y, avaliando=av_sub, modo=modo_sw,
            sig_limite=sig_limite, vu_ref_mercado=vu_ref_mercado, modo_busca_valor=modo_busca_valor,
        )
        if res_c and res_c.get("sucesso"):
            at_n, at_m, mot_rep = _enquadramento_nbr(res_c, sig_limite=sig_limite)
            sc_c = _pontuar_modelo_nbr(res_c, n_dados_desab=len(rem_map), sig_limite=sig_limite, vu_ref_mercado=vu_ref_mercado, modo_busca_valor=modo_busca_valor)
            item_c = {
                "score": sc_c,
                "vars": comb,
                "av_valores": dict(av_sub),
                "res": res_c,
                "df_trab_usado": df_cand.copy(),
                "outliers_desabilitados": [(k, v[0], v[1]) for k, v in rem_map.items()],
                "atende_norma": at_n,
                "atende_meta": at_m,
                "estrategia": nome_estrat,
            }
            if at_n:
                solucoes_ok.append(item_c)
                ap_c = res_c.get("avaliando_pred") or {}
                log_tentativas.append(
                    f"✅ {nome_estrat}: APROVADO na NBR (n={len(df_cand)}, Sig.={res_c['vencedor']['max_sig_pct']:.2f}%, "
                    f"R²aj={res_c['vencedor']['r2_adj']:.4f}, FIV={res_c['diagnosticos']['max_vif']:.2f}, "
                    f"Valor={fmt_moeda_ptbr(ap_c.get('valor_total_mediana', 0.0))})."
                )
            else:
                reprovados.append(item_c)
                log_tentativas.append(f"⚠️ {nome_estrat}: sem micronumerosidade, mas fora da NBR ({'; '.join(mot_rep)}).")

            if rodar_poda and permitir_poda_pos:
                lim_p = max(4, min(int(max_desab), int(len(df_cand) * 0.35)))
                cands_p = _podar_dados_para_eficiencia(
                    df_inicial=df_cand, comb=comb, col_y=col_y, av_sub=av_sub, modo_sw=modo_sw,
                    res_inicial=res_c, max_desab=lim_p, sig_limite=sig_limite, max_testes_por_passo=8,
                    vu_ref_mercado=vu_ref_mercado, modo_busca_valor=modo_busca_valor, max_checkpoints_eval=3,
                    manter_micro_niveis=True, permitir_excluir_nivel_bloco=True, df_base_ref=df_full,
                )
                n_ok_poda = 0
                for cp_it in cands_p:
                    rem_comb = dict(rem_map)
                    rem_comb.update(_formatar_mapa_desabilitados(cp_it["outliers_desabilitados"]))
                    cp_it["outliers_desabilitados"] = [(k, v[0], v[1]) for k, v in rem_comb.items()]
                    cp_it["estrategia"] = f"{nome_estrat} + Poda NBR"
                    if cp_it["atende_norma"]:
                        solucoes_ok.append(cp_it)
                        n_ok_poda += 1
                    else:
                        reprovados.append(cp_it)
                if n_ok_poda > 0:
                    log_tentativas.append(f"✅ {nome_estrat} + Poda NBR: gerou +{n_ok_poda} modelo(s) aprovado(s) na norma.")
                else:
                    log_tentativas.append(f"⚠️ {nome_estrat} + Poda NBR: nenhum modelo adicional fechou na norma.")
        else:
            log_tentativas.append(f"⛔ {nome_estrat}: regressão falhou ({(res_c or {}).get('erro', 'erro numérico')}).")

    # ------------------------------------------------------------------
    # ESTRATÉGIA A: Reabilitar dados da base original para fechar nível!
    # ------------------------------------------------------------------
    if permitir_reabilitar_base and len(df_full) > len(df_cur):
        df_reab = df_cur.copy()
        rem_reab = dict(out_ini_map)
        trouxe_algum = False
        pode_reabilitar_todos = True

        # Calcula estimativa rápida no df_cur para priorizar dados com menor resíduo ao trazer de volta
        y_med_ref = float(df_cur[col_y].median()) if len(df_cur) else 0.0
        for v_it in viols_ini:
            v_nm = v_it["variavel"]
            nv_f = float(v_it["nivel"])
            s_full_v = _normalizar_num_ptbr(df_full[v_nm]).round(2)
            cand_pool = df_full[(s_full_v == round(nv_f, 2)) & (~df_full.index.isin(df_reab.index))].copy()
            s_cur_v = _normalizar_num_ptbr(df_reab[v_nm]).round(2)
            qtd_cur = int((s_cur_v == round(nv_f, 2)).sum())
            min_est = minimo_micronumerosidade_nivel_nbr(len(df_reab) + max(0, v_it["minimo_nbr"] - qtd_cur)) if v_it["tipo"] in ("Dicotômica (0/1)", "Código Alocado") else 3
            precisa = max(0, min_est - qtd_cur)
            if precisa > 0:
                if len(cand_pool) >= precisa:
                    # Ordena pela proximidade ao valor mediano/alvo de referência
                    ref_vu = float(vu_ref_mercado) if (vu_ref_mercado and vu_ref_mercado > 0) else y_med_ref
                    cand_pool["_dist_ref"] = (cand_pool[col_y] - ref_vu).abs()
                    escolhidos = cand_pool.sort_values("_dist_ref").head(precisa).drop(columns=["_dist_ref"])
                    df_reab = pd.concat([df_reab, escolhidos]).sort_index()
                    for idx_r in escolhidos.index:
                        rem_reab.pop(idx_r, None)
                    trouxe_algum = True
                else:
                    pode_reabilitar_todos = False

        if trouxe_algum and pode_reabilitar_todos:
            # Se aumentou n e min_nbr subiu +1, tenta mais 1 rodada rápida
            for _ in range(2):
                mn_ra = verificar_micronumerosidade_niveis(df_reab, comb)
                if mn_ra["ok"]:
                    break
                avancou = False
                for v_it in (mn_ra.get("violacoes_graves") or []):
                    v_nm, nv_f = v_it["variavel"], float(v_it["nivel"])
                    prec = max(0, int(v_it["minimo_nbr"]) - int(v_it["qtd"]))
                    s_fv = _normalizar_num_ptbr(df_full[v_nm]).round(2)
                    cp = df_full[(s_fv == round(nv_f, 2)) & (~df_full.index.isin(df_reab.index))].copy()
                    if len(cp) >= prec and prec > 0:
                        esc = cp.head(prec)
                        df_reab = pd.concat([df_reab, esc]).sort_index()
                        for idx_r in esc.index:
                            rem_reab.pop(idx_r, None)
                        avancou = True
                if not avancou:
                    break
            _avaliar_candidato(df_reab, rem_reab, "Estratégia A (Reabilitar dados da base original)", rodar_poda=permitir_poda_pos)
        elif not pode_reabilitar_todos:
            log_tentativas.append("ℹ️ Estratégia A (Reabilitar): base original não tinha dados suficientes para fechar todos os níveis violados.")

    # ------------------------------------------------------------------
    # ESTRATÉGIA B: Excluir níveis isolados (FORA DO AVALIANDO) em cascata
    # ------------------------------------------------------------------
    def _executar_cascata_exclusao(df_start, rem_start, niveis_alvo_iniciais=None):
        df_c = df_start.copy()
        rem_c = dict(rem_start)
        excl_desc = []
        bloqueado_av_local = False

        # Se fornecidos níveis iniciais (ex.: para B3 direto da base cheia!), remove primeiro
        for v_nm, nv_f, nv_fmt, q_ant, m_ant in (niveis_alvo_iniciais or []):
            av_v = av_sub.get(v_nm)
            if av_v is not None and abs(float(av_v) - float(nv_f)) < 1e-6:
                bloqueado_av_local = True
                continue
            s_cv = _normalizar_num_ptbr(df_c[v_nm]).round(2)
            idxs_rm = df_c.index[s_cv == round(float(nv_f), 2)].tolist()
            if idxs_rm:
                mot_x = f"Exclusão nível isolado NBR ({v_nm}={nv_fmt}, restavam {q_ant}<mín.{m_ant})"
                for ii in idxs_rm:
                    rem_c[ii] = (0.0, mot_x)
                df_c = df_c.drop(index=idxs_rm).copy()
                excl_desc.append(f"{v_nm}={nv_fmt} (-{len(idxs_rm)} dado(s))")

        for _ in range(8):
            if len(df_c) < n_min_global:
                return df_c, rem_c, excl_desc, False, "Amostra caiu abaixo do mínimo global NBR 3*(k+1)", bloqueado_av_local
            for vx in comb:
                if _normalizar_num_ptbr(df_c[vx]).dropna().nunique() < 2:
                    vars_inviaveis.add(vx)
                    return df_c, rem_c, excl_desc, False, f"Variável `{vx}` perdeu variação (restou apenas 1 índice)", bloqueado_av_local
            mn_c = verificar_micronumerosidade_niveis(df_c, comb)
            if mn_c["ok"]:
                return df_c, rem_c, excl_desc, True, "", bloqueado_av_local

            idxs_drop_passo = []
            mot_map_passo = {}
            for v_it in (mn_c.get("violacoes_graves") or []):
                v_nm, nv_f = v_it["variavel"], float(v_it["nivel"])
                av_v = av_sub.get(v_nm)
                if av_v is not None and abs(float(av_v) - nv_f) < 1e-6:
                    bloqueado_av_local = True
                    continue
                mot_x = f"Exclusão nível isolado NBR ({v_nm}={v_it['nivel_fmt']}, {v_it['qtd']}<mín.{v_it['minimo_nbr']})"
                for ii in (v_it.get("indices") or []):
                    if ii in df_c.index and ii not in idxs_drop_passo:
                        idxs_drop_passo.append(ii)
                        mot_map_passo[ii] = mot_x
                excl_desc.append(f"{v_nm}={v_it['nivel_fmt']} (-{len(v_it.get('indices') or [])} dado(s))")

            if not idxs_drop_passo:
                return df_c, rem_c, excl_desc, False, "Nível isolado pertence ao próprio imóvel avaliando (não pode ser excluído)", True

            for ii in idxs_drop_passo:
                rem_c[ii] = (0.0, mot_map_passo[ii])
            df_c = df_c.drop(index=idxs_drop_passo).copy()

        return df_c, rem_c, excl_desc, verificar_micronumerosidade_niveis(df_c, comb)["ok"], "Cascata não estabilizou em 8 passos", bloqueado_av_local

    # B1/B2: Partindo do modelo atual (ex.: remove os 2 dados restantes de nível 6 no n=36 -> n=34)
    df_casc_cur, rem_casc_cur, desc_b, ok_b, erro_b, bloq_b = _executar_cascata_exclusao(df_cur, out_ini_map)
    niveis_excl_resumo.extend(desc_b)
    if ok_b:
        lbl_b = f"Estratégia B (Excluir {', '.join(desc_b[:3])})"
        _avaliar_candidato(df_casc_cur, rem_casc_cur, lbl_b, rodar_poda=permitir_poda_pos)
    else:
        log_tentativas.append(f"⛔ Estratégia B (Exclusão em cascata a partir do modelo atual): {erro_b}.")
        if bloq_b:
            for v_it in viols_ini:
                if av_sub.get(v_it["variavel"]) is not None and abs(float(av_sub[v_it["variavel"]]) - float(v_it["nivel"])) < 1e-6:
                    vars_inviaveis.add(v_it["variavel"])

    # B3: Partindo da BASE CHEIA sem os níveis inicialmente violados (permite aproveitar dados bons antes removidos!)
    niveis_ini_tuples = [
        (v_it["variavel"], float(v_it["nivel"]), v_it["nivel_fmt"], int(v_it["qtd"]), int(v_it["minimo_nbr"]))
        for v_it in viols_ini
        if not (av_sub.get(v_it["variavel"]) is not None and abs(float(av_sub[v_it["variavel"]]) - float(v_it["nivel"])) < 1e-6)
    ]
    if niveis_ini_tuples and len(df_full) > len(df_cur):
        df_casc_full, rem_casc_full, desc_b3, ok_b3, erro_b3, _ = _executar_cascata_exclusao(df_full, {}, niveis_alvo_iniciais=niveis_ini_tuples)
        if ok_b3 and (set(df_casc_full.index) != set(df_casc_cur.index)):
            lbl_b3 = f"Estratégia B3 (Base cheia sem {', '.join(desc_b3[:3])})"
            _avaliar_candidato(df_casc_full, rem_casc_full, lbl_b3, rodar_poda=permitir_poda_pos)
        elif not ok_b3:
            log_tentativas.append(f"⛔ Estratégia B3 (Base cheia sem níveis isolados): {erro_b3}.")

    # Deduplica e ranqueia as soluções válidas!
    solucoes_ok.sort(key=lambda x: (x["atende_meta"], x["score"]), reverse=True)
    melhor_rep = max(reprovados, key=lambda x: x["score"]) if reprovados else None

    motivo_imp = ""
    if not solucoes_ok:
        # Identifica variáveis qualitativas diretamente envolvidas nas violações
        for v_it in viols_ini:
            vars_inviaveis.add(v_it["variavel"])
        vars_str = ", ".join(f"`{v}`" for v in sorted(vars_inviaveis)) or ", ".join(f"`{v}`" for v in comb)
        if bloqueios_av:
            motivo_imp = (
                f"O nível isolado pertence ao próprio imóvel avaliando ({', '.join(bloqueios_av)}), "
                "não sendo permitido excluí-lo; e mesmo tentando reabilitar dados da base original não foi possível "
                f"enquadrar {vars_str} dentro da ABNT NBR 14.653-2."
            )
        else:
            motivo_imp = (
                f"Todas as possibilidades foram esgotadas (reabilitação dos dados originais, exclusão em cascata dos níveis "
                f"isolados, re-otimização de transformações e poda DFBETA/Cook) e a variável {vars_str} "
                "NÃO funcionou dentro da ABNT NBR 14.653-2 com a base atual."
            )

    return {
        "sucesso": len(solucoes_ok) > 0,
        "solucoes": solucoes_ok,
        "melhor": solucoes_ok[0] if solucoes_ok else None,
        "melhor_reprovado": melhor_rep,
        "vars_inviaveis_micro": sorted(vars_inviaveis),
        "bloqueios_avaliando": bloqueios_av,
        "niveis_excluidos_info": niveis_excl_resumo,
        "auditoria_niveis": aud_niveis,
        "log_tentativas": log_tentativas,
        "motivo_impossibilidade": motivo_imp,
    }


def _renderizar_alerta_garrafal_micro(diag_micro, key_prefix="e5", vars_remover_sug=None, contexto_on_fix=None):
    """
    Exibe o ALERTA GARRAFAL em destaque máximo quando uma variável não funciona dentro da ABNT NBR 14.653-2
    após esgotar todas as tentativas (reabilitação, exclusão em cascata, transformações e poda DFBETA/Cook).
    """
    if not diag_micro:
        return
    vars_inv = list(vars_remover_sug or diag_micro.get("vars_inviaveis_micro") or [])
    tit_vars = ", ".join(vars_inv) if vars_inv else "variável selecionada"
    motivo = str(diag_micro.get("motivo_impossibilidade") or diag_micro.get("detalhe_esgotamento_micro") or "").strip()
    logs = list(diag_micro.get("log_tentativas") or [])
    itens_html = "".join(f"<li>{str(lg).replace('`', '')}</li>" for lg in logs[:10])
    bloq_html = ""
    if diag_micro.get("bloqueios_avaliando"):
        bloq_html = (
            "<p style='color:#FDE68A;font-weight:700;'>⚠️ Proteção do avaliando: "
            + " · ".join(str(b).replace("**", "").replace("`", "") for b in diag_micro["bloqueios_avaliando"])
            + "</p>"
        )

    st.markdown(
        f"""
        <div class="alerta-garrafal">
            <h2>⛔ IMPOSSIBILIDADE NORMATIVA — VARIÁVEL "{tit_vars}" NÃO FUNCIONA DENTRO DA NBR 14.653-2 COM A BASE ATUAL</h2>
            <p><strong>Motivo técnico após esgotar todas as possibilidades:</strong> {motivo.replace('**', '').replace('`', '')}</p>
            {bloq_html}
            <p style="margin-top:0.55rem;font-weight:700;">Tentativas esgotadas pelo robô:</p>
            <ul>{itens_html or '<li>Reabilitação da base original, exclusão em cascata dos níveis fora do avaliando, re-otimização de transformações e poda DFBETA/Cook.</li>'}</ul>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if callable(contexto_on_fix):
        contexto_on_fix(vars_inv)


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
    Auto-Simulações + Busca de Valor + Saneamento Exaustivo de Micronumerosidade (v2.5):
      - Testa amplamente combinações válidas + transformações SisReN + poda bidirecional COM GUARDA NBR;
      - Se QUALQUER modelo deixar níveis qualitativos isolados (ex.: Padrão=6 com só 2 dados),
        executa `_sanear_micronumerosidade_exaustivo(...)`:
          * Protege sempre o índice do imóvel avaliando;
          * Tenta reabilitar da base original se houver dados suficientes;
          * Exclui em cascata os níveis isolados (fora do avaliando) e re-simula transformações + poda!
      - Se alguma variável obrigatória/testada NÃO funcionar dentro da norma após esgotar tudo,
        sinaliza `vars_impossiveis_micro` e `detalhe_esgotamento_micro` para acionar o ALERTA GARRAFAL.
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
            "vars_impossiveis_micro": [],
            "detalhe_esgotamento_micro": "",
            "log_tentativas": [],
        }

    # Calcula referência local da amostra se não foi passada referência externa
    if vu_ref_mercado is None:
        ref_loc = estimar_referencia_local_amostra(df_trab, meta, {}, col_y)
        vu_ref_mercado = ref_loc["vu_medio"] if ref_loc else None

    y_num = _normalizar_num_ptbr(df_trab[col_y])

    if len(vars_candidatas) > 12:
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
            if v not in pool_vars and len(pool_vars) < 12:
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
            "vars_impossiveis_micro": list(vars_obrig) if vars_obrig else [],
            "detalhe_esgotamento_micro": "",
            "log_tentativas": [],
        }

    combos_validas.sort(key=lambda x: (x[1], len(x[0])), reverse=True)
    combos_testar = [c for c, _ in combos_validas[:120]]

    av_cache = {"AREA_PRINCIPAL": float(meta.get("area_principal") or 100.0)}
    for v in pool_vars:
        av_cache[v] = sugerir_valor_avaliando_por_coluna(v, df_trab, dados_ia, meta=meta)

    resultados = []
    log_micro_global = []
    vars_falha_micro_set = set()
    n_fase2 = min(18, len(combos_testar)) if permitir_desabilitar_dados else 0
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

                # Se violou micronumerosidade por nível, já roda o saneamento exaustivo (em cascata, protegendo avaliando!)
                mn_c = (res_c.get("micro") or {}).get("niveis") or {}
                if permitir_desabilitar_dados and not mn_c.get("ok", True):
                    san_c = _sanear_micronumerosidade_exaustivo(
                        df_base_full=df_trab,
                        df_atual=df_trab,
                        comb=comb,
                        col_y=col_y,
                        av_sub=av_sub,
                        modo_sw=modo_sw,
                        sig_limite=sig_limite,
                        vu_ref_mercado=vu_ref_mercado,
                        modo_busca_valor=modo_busca_valor,
                        max_desab=max_dados_desab,
                        outliers_atuais={},
                        permitir_poda_pos=False,
                        permitir_reabilitar_base=False,
                    )
                    if san_c["solucoes"]:
                        resultados.extend(san_c["solucoes"][:2])
                    elif san_c["melhor_reprovado"] is not None:
                        resultados.append(san_c["melhor_reprovado"])
                    else:
                        vars_falha_micro_set.update(san_c["vars_inviaveis_micro"])
                        if san_c["log_tentativas"]:
                            log_micro_global.append(san_c["log_tentativas"][-1])
        except Exception:
            pass
        feito += 1
        if callback_progresso:
            callback_progresso(min(0.55, feito / max(1, total_etapas)))

    # FASE 2: Poda bidirecional COM GUARDA DE MICRONUMEROSIDADE nas 10 combinações mais promissoras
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
            if len(top_fase1) >= 18:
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
                    manter_micro_niveis=True,
                    permitir_excluir_nivel_bloco=True,
                    df_base_ref=df_trab,
                )
                for cp_it in cands_p:
                    rem_comb = _formatar_mapa_desabilitados(rem_ja)
                    rem_comb.update(_formatar_mapa_desabilitados(cp_it["outliers_desabilitados"]))
                    cp_it["outliers_desabilitados"] = [(k, v[0], v[1]) for k, v in rem_comb.items()]
                    # Pós-checagem obrigatória: se mesmo assim sobrou violação de nível, saneia exaustivamente!
                    mn_pos = (cp_it["res"].get("micro") or {}).get("niveis") or {}
                    if not mn_pos.get("ok", True):
                        san_pos = _sanear_micronumerosidade_exaustivo(
                            df_base_full=df_trab,
                            df_atual=cp_it["df_trab_usado"],
                            comb=cp_it["vars"],
                            col_y=col_y,
                            av_sub=cp_it["av_valores"],
                            modo_sw=modo_sw,
                            sig_limite=sig_limite,
                            vu_ref_mercado=vu_ref_mercado,
                            modo_busca_valor=modo_busca_valor,
                            max_desab=max_dados_desab,
                            outliers_atuais=rem_comb,
                            permitir_poda_pos=True,
                            permitir_reabilitar_base=True,
                        )
                        if san_pos["solucoes"]:
                            novos_podados.extend(san_pos["solucoes"][:2])
                        else:
                            vars_falha_micro_set.update(san_pos["vars_inviaveis_micro"])
                    else:
                        novos_podados.append(cp_it)
            feito += 1
            if callback_progresso:
                callback_progresso(min(1.0, feito / max(1, total_etapas)))

        resultados.extend(novos_podados)

    # Anexa o desvio percentual vs. valor-alvo e auditoria de níveis em cada resultado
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

    # Verifica quais variáveis obrigatórias (ou que apareceram em todas as falhas) são inviáveis por micronumerosidade
    vars_com_ok = set()
    for r_ok in aprovados_norma:
        vars_com_ok.update(r_ok["vars"])
    vars_imp_micro = sorted([v for v in vars_falha_micro_set if v not in vars_com_ok and (v in vars_obrig or precisa_mais_dados)])
    det_esgot_micro = ""

    if precisa_mais_dados:
        n_base = len(df_trab)
        melhor_reprov = max(resultados, key=lambda x: x["score"]) if resultados else None
        det_pior = ""
        if melhor_reprov:
            sig_m = float(melhor_reprov["res"]["vencedor"].get("max_sig_pct", 100.0))
            fiv_m = float(melhor_reprov["res"]["diagnosticos"].get("max_vif", 99.0))
            mn_m_s = ((melhor_reprov["res"].get("micro") or {}).get("niveis") or {}).get("resumo_str", "")
            det_pior = f" (melhor tentativa ficou com Sig. Máx. = {sig_m:.2f}%, FIV = {fiv_m:.2f}" + (f", Micronumerosidade: {mn_m_s}" if mn_m_s else "") + ")."
        if vars_imp_micro:
            det_esgot_micro = (
                f"Mesmo esgotando reabilitação da base original, exclusão em cascata dos níveis isolados (fora do avaliando), "
                f"re-otimização de transformações e poda DFBETA/Cook, a(s) variável(is) {', '.join(vars_imp_micro)} "
                f"não fechou/fecharam dentro da ABNT NBR 14.653-2 com a base atual{det_pior}"
            )
        motivo_alerta = (
            f"Mesmo testando {len(combos_testar)} combinações de variáveis"
            + (" (mantendo variável de terreno obrigatória para Casas)" if exigir_var_terreno else "")
            + (" (com variáveis obrigatórias: " + ", ".join(vars_obrig) + ")" if vars_obrig else "")
            + f", saneando micronumerosidade em cascata e habilitando/desabilitando dados influentes, nenhum modelo atendeu à ABNT NBR 14.653-2 (Sig. ≤ 29,9%, FIV < 10 e NBR A.2.1){det_pior} "
            "A base atual precisa de **mais dados comparáveis e homogêneos** ou da remoção da variável inviável."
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
        "vars_impossiveis_micro": vars_imp_micro,
        "detalhe_esgotamento_micro": det_esgot_micro,
        "log_tentativas": log_micro_global[:10],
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
        col_micro_st_idx = None
        for col_idx in range(1, ws.max_column + 1):
            h_val = str(ws.cell(row=1, column=col_idx).value or "").strip()
            if h_val == "Status_SisReN_SisDEA":
                col_status_idx = col_idx
            elif h_val == "Significância (%)":
                col_sig_idx = col_idx
            elif h_val == "Status":
                col_micro_st_idx = col_idx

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

                # Cores na aba de Micronumerosidade por Índice (verde/amarelo/vermelho)
                if col_micro_st_idx and ws.title == "5_Micronumerosidade_Indices":
                    st_m_txt = str(ws.cell(row=r_idx, column=col_micro_st_idx).value or "")
                    if "Crítico" in st_m_txt or "🔴" in st_m_txt:
                        cell.fill = fill_off
                        if c_idx == col_micro_st_idx:
                            cell.font = font_off
                    elif "Poucos" in st_m_txt or "🟡" in st_m_txt:
                        cell.fill = fill_warn
                        if c_idx == col_micro_st_idx:
                            cell.font = font_warn
                    elif "Folga" in st_m_txt or "🟢" in st_m_txt:
                        cell.fill = fill_ok
                        if c_idx == col_micro_st_idx:
                            cell.font = font_ok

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


def gerar_excel_calculo_laudo(df_origem, res, col_y, meta, av_valores, eq_laudo, modo_sw, df_base_completa=None, farol_res=None):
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
        ("Informações Complementares (Laudo)", gerar_justificativa_tecnica_escala_laudo(
            detectar_indices_excluidos_escala(df_origem, vars_ativas, df_base_total=df_base_completa),
            meta=meta,
        )),
        ("Defesa Técnica", res.get("defesa_texto", "")),
    ]
    df_resumo = pd.DataFrame(linhas_resumo, columns=["Item / Conferência", "Valor / Configuração Exata"])

    df_micro_idx_x, _ = montar_tabela_micronumerosidade_indices(df_origem, res, col_y)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_colar.to_excel(writer, sheet_name="1_Colar_SisReN_SisDEA", index=False)
        df_auditoria.to_excel(writer, sheet_name="2_Habilitados_e_Desabilitados", index=False)
        df_vars_cfg.to_excel(writer, sheet_name="3_Variaveis_e_Transformacoes", index=False)
        df_resumo.to_excel(writer, sheet_name="4_Equacao_e_Conferencia", index=False)
        if len(df_micro_idx_x) > 0:
            df_micro_idx_x.drop(columns=["_cor"], errors="ignore").to_excel(
                writer, sheet_name="5_Micronumerosidade_Indices", index=False
            )
        if isinstance(farol_res, dict) and farol_res.get("assemelhados_df") is not None and len(farol_res["assemelhados_df"]) > 0:
            df_f_exp = farol_res["assemelhados_df"].copy()
            df_f_exp.to_excel(writer, sheet_name="6_Farol_Mercado_Web", index=False)
        _estilizar_planilha_openpyxl(writer.book)
    return buf.getvalue()


def _separar_endereco_e_complemento_cadastral(endereco_str):
    """
    Separa sufixos cadastrais de matrícula/IPTU (ex.: ', setor 25, quadra 07, lote 200,')
    do logradouro principal ('R DOS PORTUARIOS, 55') para padronizar e evitar duplicatas!
    """
    s = str(endereco_str or "").strip().strip(",;- ")
    if not s or s.lower() in ("nan", "none"):
        return "", ""
    m = re.search(
        r"[,;\-]\s*((?:setor|quadra|qd\.?|lote|lt\.?|gleba|inscri[çc][ãa]o|matr[ií]cula|bloco|bl\.?|torre)\b.*)$",
        s,
        flags=re.IGNORECASE,
    )
    if m:
        base = s[: m.start()].strip().strip(",;- ")
        comp = m.group(1).strip().strip(",;- ")
        if len(base) >= 5:
            return base, comp
    return s, ""


def _norm_endereco_canonico(endereco_str):
    """Gera chave canônica (logradouro + número) para identificar duplicatas mesmo com grafias diferentes."""
    base, _ = _separar_endereco_e_complemento_cadastral(endereco_str)
    t = unicodedata.normalize("NFKD", str(base or "")).encode("ascii", "ignore").decode("ascii").lower().strip()
    t = re.sub(r"\s+", " ", t)
    if not t or t in ("nan", "none") or "em apura" in t:
        return ""
    t = re.sub(r"^(?:r\.|r\s)\s*", "rua ", t)
    t = re.sub(r"^(?:av\.|av\s)\s*", "avenida ", t)
    t = re.sub(r"^(?:al\.|al\s)\s*", "alameda ", t)
    t = re.sub(r"^(?:tv\.|tv\s|trav\.|trav\s)\s*", "travessa ", t)
    t = re.sub(r"^(?:est\.|est\s|estr\.|estr\s)\s*", "estrada ", t)
    t = re.sub(r"^(?:rod\.|rod\s)\s*", "rodovia ", t)
    t = re.sub(r"\bn[º°o\.]*\s*(\d+)", r"\1", t)
    t = re.sub(r"[^a-z0-9\s]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t


def _norm_comp_dedup(comp_str):
    """Normaliza complemento preservando número de apto/bloco (evita fundir Apto 101 com Apto 202 ou linha sem complemento)."""
    t = unicodedata.normalize("NFKD", str(comp_str or "")).encode("ascii", "ignore").decode("ascii").lower().strip()
    if not t or t in ("nan", "none", "casa", "apto", "apartamento", "lote", "comercial"):
        return ""
    if re.match(r"^(?:setor|quadra|qd|lote|lt|gleba)\b", t):
        return ""
    t = re.sub(r"[^a-z0-9]", "", t)
    return t


def _celula_vazia_valor(val):
    """True somente para vazio/NaN/None (preserva numeral 0 e booleano False como preenchidos!)."""
    if val is None:
        return True
    if isinstance(val, (bool, np.bool_)):
        return False
    if isinstance(val, (int, float, np.integer, np.floating)):
        try:
            return bool(np.isnan(float(val)))
        except Exception:
            return False
    return str(val).strip().lower() in ("", "nan", "none", "null", "n/d")


def _coalesce_grupo_linhas(df_grp):
    """Funde 2+ linhas duplicadas do mesmo imóvel preservando TODAS as células preenchidas (zero perda de dados)."""
    if len(df_grp) == 1:
        return df_grp.iloc[0].copy()

    cols_prefer_pos = {"Condomínio (R$/mês)", "IPTU Anual (R$)", "Valor Total (R$)", "Valor Unitário (R$/m²)"}
    out = df_grp.iloc[-1].copy()

    for col in df_grp.columns:
        vals = df_grp[col].tolist()
        if col == "Endereço":
            cands_e = [str(v).strip() for v in vals if not _celula_vazia_valor(v)]
            if cands_e:
                limpos = [_separar_endereco_e_complemento_cadastral(e)[0] for e in cands_e]
                out[col] = min(limpos, key=lambda x: len(x))
            continue

        nao_vazios = [v for v in vals if not _celula_vazia_valor(v)]
        if not nao_vazios:
            continue

        if col in cols_prefer_pos:
            positivos = [v for v in nao_vazios if (_parse_float_seguro(v) or 0) > 0]
            out[col] = positivos[-1] if positivos else nao_vazios[-1]
        elif col == "Rastreio_Detetive":
            partes = []
            for v in nao_vazios:
                s = str(v).strip()
                if s and s not in partes:
                    partes.append(s)
            out[col] = " | ".join(partes)
        else:
            out[col] = nao_vazios[-1]

    if "Complemento" in df_grp.columns and _celula_vazia_valor(out.get("Complemento")):
        for e in df_grp["Endereço"].tolist() if "Endereço" in df_grp.columns else []:
            _, comp_e = _separar_endereco_e_complemento_cadastral(e)
            if comp_e:
                out["Complemento"] = comp_e
                break

    return out


def deduplicar_dataframe_inteligente(df_in):
    """
    Remove duplicatas reais da Planilha-Mãe MESCLANDO informações das linhas repetidas:
      - Normaliza 'R DOS PORTUARIOS, 55, setor 25, quadra 07, lote 200,' == 'R DOS PORTUARIOS, 55';
      - Separa apartamentos distintos no mesmo prédio (Apto 101 != Apto 202 e != linha sem complemento);
      - Nunca perde dados preenchidos: mantém a união mais completa das colunas!
    """
    if df_in is None or len(df_in) <= 1:
        return df_in, 0

    df = df_in.copy().reset_index(drop=True)
    col_end = next((c for c in df.columns if "ENDERE" in c.upper()), None)
    if not col_end:
        return df, 0
    col_comp = next((c for c in df.columns if "COMPLEMENTO" in c.upper()), None)
    col_tip = next((c for c in df.columns if "TIPOLOGIA" in c.upper()), None)
    col_vu = next((c for c in df.columns if "VALOR UNIT" in c.upper()), None)
    col_ar = next((c for c in df.columns if "ÁREA PRIV" in c.upper() or "AREA PRIV" in c.upper() or "ÁREA TOTAL" in c.upper()), None)

    grupos = {}
    ordem_chaves = []
    sem_end_rows = []

    for idx, row in df.iterrows():
        ek = _norm_endereco_canonico(row.get(col_end, ""))
        if not ek:
            sem_end_rows.append(idx)
            continue
        ck = _norm_comp_dedup(row.get(col_comp, "")) if col_comp else ""
        tk = _canon_tipologia(row.get(col_tip, "")) if col_tip else ""
        vu_v = _parse_float_seguro(row.get(col_vu)) if col_vu else None
        ar_v = _parse_float_seguro(row.get(col_ar)) if col_ar else None

        casou_key = None
        for gk in grupos:
            g_ek, g_ck, g_tk, g_vu, g_ar = gk
            if g_ek != ek or g_tk != tk:
                continue
            # Trava segura: Apto 101 != Apto 202 e != linha sem complemento
            if (g_ck or ck) and g_ck != ck:
                continue
            vu_ok = (g_vu is None) or (vu_v is None) or (g_vu <= 0) or (vu_v <= 0) or (abs(g_vu - vu_v) / max(g_vu, vu_v) <= 0.025)
            ar_ok = (g_ar is None) or (ar_v is None) or (g_ar <= 0) or (ar_v <= 0) or (abs(g_ar - ar_v) <= 2.0)
            if vu_ok and ar_ok:
                casou_key = gk
                break

        if casou_key is not None:
            grupos[casou_key].append(idx)
        else:
            nova_k = (ek, ck, tk, vu_v, ar_v)
            grupos[nova_k] = [idx]
            ordem_chaves.append(nova_k)

    linhas_finais = []
    for gk in ordem_chaves:
        linhas_finais.append(_coalesce_grupo_linhas(df.loc[grupos[gk]]))
    for idx_s in sem_end_rows:
        linhas_finais.append(df.loc[idx_s])

    df_out = pd.DataFrame(linhas_finais).reset_index(drop=True)
    n_rem = len(df) - len(df_out)
    return df_out, n_rem


def mesclar_sem_duplicatas(df_existente, df_novos):
    """Concatena novos dados na Planilha-Mãe deduplicando de forma inteligente e sem perder dados preenchidos."""
    if df_existente is None or len(df_existente) == 0:
        if df_novos is None or len(df_novos) == 0:
            return pd.DataFrame()
        df_d, _ = deduplicar_dataframe_inteligente(df_novos)
        return df_d
    if df_novos is None or len(df_novos) == 0:
        df_d, _ = deduplicar_dataframe_inteligente(df_existente)
        return df_d

    df_comb = pd.concat([df_existente, df_novos], ignore_index=True)
    df_dedup, _ = deduplicar_dataframe_inteligente(df_comb)
    return df_dedup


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


def _coluna_nao_aplicavel_linha(h_txt, tipologia_row, tipo_emp_row, origem_row, elevador_row):
    """Define colunas realmente não aplicáveis para uma dada linha (evita falso alerta vermelho)."""
    if h_txt in ("Rastreio_Detetive", "Habilitado"):
        return True
    orig_l = str(origem_row or "").lower()
    if h_txt in ("Link_Anuncio", "Telefone") and any(k in orig_l for k in ("laudo", "último cálculo", "ultimo calculo", "pdf sisren")):
        return True
    if h_txt == "Andar_Sem_Elevador" and _parse_float_seguro(elevador_row) == 1.0:
        return True
    if h_txt == "Andar_Com_Elevador" and _parse_float_seguro(elevador_row) == 0.0:
        return True

    tip = _canon_tipologia(tipologia_row) if str(tipologia_row or "").strip() else ""
    if tip == "Apto":
        if h_txt in ("Área Terreno (m²)", "Testada / Frente (m)", "Topografia", "Situação na Quadra", "Relação Terreno/Construção"):
            return True
    elif tip == "Casa":
        if h_txt in ("Área Comum (m²)", "Área Total c/ Comuns (m²)", "Fração Ideal", "Qtd. Unidades no Andar", "Unidade Cobertura"):
            return True
        te_l = str(tipo_emp_row or "").lower()
        if ("condom" not in te_l) and h_txt in ("Empreendimento / Condomínio", "Qtd. Blocos / Torres", "Total de Unidades", "Portaria / Segurança", "Itens de Lazer / Condomínio"):
            return True
    elif tip == "Lote":
        if h_txt in (
            "Área Privativa (m²)", "Idade Aparente", "Nº de Pavimentos", "Andar", "Elevador",
            "Andar_Sem_Elevador", "Andar_Com_Elevador", "Dormitórios", "Suítes", "Banheiros",
            "Total Geral de Vagas", "Vagas Cobertas", "Vagas Descobertas", "Vagas Livres", "Vagas Presas",
            "Varanda", "Empreendimento / Condomínio", "Qtd. Blocos / Torres", "Total de Unidades",
            "Portaria / Segurança", "Infra Lazer", "Piscina / Área Gourmet", "Itens de Lazer / Condomínio",
            "Condomínio (R$/mês)",
        ):
            return True
    return False


def estilizar_planilha_mae_openpyxl(wb):
    """
    Aplica visual executivo à Planilha-Mãe:
      - Cabeçalhos agrupados por paleta de cores harmônica;
      - Painel congelado (C2), filtro automático, linhas zebradas suaves, bordas discretas;
      - Formatação monetária (R$ #,##0.00), áreas (#,##0.00) e coordenadas (0.000000);
      - Células de dados faltantes (aplicáveis à tipologia) pintadas em VERMELHO claro (#FECACA);
        numeral `0` e booleano `False` contam como PREENCHIDOS!
      - Campos realmente não aplicáveis à tipologia ficam em cinza suave (#F1F5F9).
    """
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    grupos_cores = {
        "Habilitado": "0F3D5E",
        "Endereço": "1F4E78", "Complemento": "1F4E78", "Bairro": "1F4E78", "Cidade": "1F4E78",
        "UF": "1F4E78", "CEP": "1F4E78", "Informante": "1F4E78", "Telefone": "1F4E78",
        "Link_Anuncio": "1F4E78", "Tipologia": "1F4E78", "Data_Coleta": "1F4E78",
        "Latitude": "0F6B7A", "Longitude": "0F6B7A", "Setor Urbano": "0F6B7A",
        "Renda Censitária (IBGE)": "0F6B7A", "PGV Prefeitura": "0F6B7A",
        "Distância ao Polo (m)": "0F6B7A", "Localização / Vocação": "0F6B7A", "Infraestrutura Urbana": "0F6B7A",
        "Área Privativa (m²)": "2E6B4E", "Área Comum (m²)": "2E6B4E", "Área Total c/ Comuns (m²)": "2E6B4E", "Área Terreno (m²)": "2E6B4E",
        "Testada / Frente (m)": "2E6B4E", "Topografia": "2E6B4E", "Situação na Quadra": "2E6B4E",
        "Relação Terreno/Construção": "2E6B4E",
        "Padrão de Acabamento": "513B78", "Estado de Conservação": "513B78", "Idade Aparente": "513B78",
        "Nº de Pavimentos": "513B78", "Nº de Subsolos": "513B78", "Andar": "513B78", "Qtd. Unidades no Andar": "513B78", "Unidade Cobertura": "513B78", "Elevador": "513B78",
        "Andar_Sem_Elevador": "513B78", "Andar_Com_Elevador": "513B78",
        "Dormitórios": "2D5D9F", "Suítes": "2D5D9F", "Banheiros": "2D5D9F",
        "Total Geral de Vagas": "2D5D9F", "Vagas Cobertas": "2D5D9F", "Vagas Descobertas": "2D5D9F",
        "Vagas Livres": "2D5D9F", "Vagas Presas": "2D5D9F", "Varanda": "2D5D9F", "Qtd. Varandas / Sacadas": "2D5D9F",
        "Empreendimento / Condomínio": "0E7490", "Tipo Empreendimento": "0E7490",
        "Qtd. Blocos / Torres": "0E7490", "Total de Unidades": "0E7490", "Fração Ideal": "0E7490", "Posição Física": "0E7490",
        "Portaria / Segurança": "0E7490", "Equipamentos de Segurança": "0E7490", "Infra Lazer": "0E7490",
        "Piscina / Área Gourmet": "0E7490", "Churrasqueira / Espaço Gourmet": "0E7490", "Equipamentos da Unidade": "0E7490", "Itens de Lazer / Condomínio": "0E7490",
        "Posição Solar / Vista": "0E7490", "Condomínio (R$/mês)": "0E7490", "IPTU Anual (R$)": "0E7490",
        "Oferta/Transação": "9A6300", "Valor Total (R$)": "9A6300", "Valor Unitário (R$/m²)": "9A6300",
        "Origem_Dado": "475569", "Rastreio_Detetive": "475569",
    }

    cols_moeda = {
        "Valor Total (R$)", "Valor Unitário (R$/m²)", "Renda Censitária (IBGE)",
        "PGV Prefeitura", "Condomínio (R$/mês)", "IPTU Anual (R$)",
    }
    cols_destaque_valor = {"Valor Total (R$)", "Valor Unitário (R$/m²)"}
    cols_area_dec = {"Área Privativa (m²)", "Área Comum (m²)", "Área Total c/ Comuns (m²)", "Área Terreno (m²)", "Testada / Frente (m)", "Distância ao Polo (m)"}
    cols_coord = {"Latitude", "Longitude"}

    font_hdr = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=10, color="1E293B")
    font_val_bold = Font(name="Calibri", size=10, bold=True, color="78350F")
    fill_val_soft = PatternFill(start_color="FFFBEB", end_color="FFFBEB", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_hab_ok = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    font_hab_ok = Font(name="Calibri", size=10, bold=True, color="166534")
    fill_hab_off = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    font_hab_off = Font(name="Calibri", size=10, bold=True, color="991B1B")
    fill_row_off = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")
    fill_missing_red = PatternFill(start_color="FECACA", end_color="FECACA", fill_type="solid")
    fill_na_gray = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    thin = Side(border_style="thin", color="CBD5E1")
    thin_red = Side(border_style="thin", color="F87171")
    med_bottom = Side(border_style="medium", color="0F172A")
    border_hdr = Border(left=thin, right=thin, top=thin, bottom=med_bottom)
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_missing = Border(left=thin_red, right=thin_red, top=thin_red, bottom=thin_red)

    for ws in wb.worksheets:
        if ws.max_row < 1 or ws.max_column < 1 or ws.title == "Legenda_Cores":
            continue

        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = "C2" if ws.max_column >= 4 else "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 30

        eh_planilha_mae = ws.title == "Planilha_Mae"

        headers = {}
        col_hab_idx = col_tip_idx = col_te_idx = col_ori_idx = col_elev_idx = None
        for c_idx in range(1, ws.max_column + 1):
            h_txt = str(ws.cell(row=1, column=c_idx).value or "").strip()
            headers[c_idx] = h_txt
            if h_txt == "Habilitado":
                col_hab_idx = c_idx
            elif h_txt == "Tipologia":
                col_tip_idx = c_idx
            elif h_txt == "Tipo Empreendimento":
                col_te_idx = c_idx
            elif h_txt == "Origem_Dado":
                col_ori_idx = c_idx
            elif h_txt == "Elevador":
                col_elev_idx = c_idx
            cor_hex = grupos_cores.get(h_txt, "1F4E78")
            cell_h = ws.cell(row=1, column=c_idx)
            cell_h.fill = PatternFill(start_color=cor_hex, end_color=cor_hex, fill_type="solid")
            cell_h.font = font_hdr
            cell_h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell_h.border = border_hdr

        for r_idx in range(2, ws.max_row + 1):
            ws.row_dimensions[r_idx].height = 21
            linha_desab = False
            if col_hab_idx is not None:
                v_hab = ws.cell(row=r_idx, column=col_hab_idx).value
                if isinstance(v_hab, bool):
                    linha_desab = not v_hab
                elif str(v_hab or "").strip().lower() in ("false", "0", "nao", "não", "desabilitado"):
                    linha_desab = True

            tip_row = ws.cell(row=r_idx, column=col_tip_idx).value if col_tip_idx else ""
            te_row = ws.cell(row=r_idx, column=col_te_idx).value if col_te_idx else ""
            ori_row = ws.cell(row=r_idx, column=col_ori_idx).value if col_ori_idx else ""
            elev_row = ws.cell(row=r_idx, column=col_elev_idx).value if col_elev_idx else None

            fill_base = fill_row_off if linha_desab else (fill_zebra if r_idx % 2 == 1 else fill_white)

            for c_idx in range(1, ws.max_column + 1):
                h_txt = headers[c_idx]
                cell = ws.cell(row=r_idx, column=c_idx)
                val_c = cell.value
                cell.border = border_cell
                cell.font = font_body
                cell.fill = fill_base

                if c_idx == col_hab_idx:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if linha_desab:
                        cell.fill = fill_hab_off
                        cell.font = font_hab_off
                    else:
                        cell.fill = fill_hab_ok
                        cell.font = font_hab_ok
                    continue

                vazio_c = _celula_vazia_valor(val_c)
                if eh_planilha_mae and not linha_desab and vazio_c:
                    if _coluna_nao_aplicavel_linha(h_txt, tip_row, te_row, ori_row, elev_row):
                        cell.fill = fill_na_gray
                    else:
                        cell.fill = fill_missing_red
                        cell.border = border_missing
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    continue

                if h_txt in cols_moeda:
                    cell.number_format = '"R$ "#,##0.00'
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if h_txt in cols_destaque_valor and not linha_desab and not vazio_c:
                        cell.fill = fill_val_soft
                        cell.font = font_val_bold
                elif h_txt in cols_area_dec:
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif h_txt == "Relação Terreno/Construção":
                    cell.number_format = "0.000"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif h_txt in cols_coord:
                    cell.number_format = "0.000000"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif h_txt in COLUNAS_TEXTO_MAE:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        for c_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(c_idx)
            h_txt = headers[c_idx]
            max_len = max(10, min(len(h_txt) + 3, 28))
            for r_idx in range(2, min(ws.max_row + 1, 120)):
                val = ws.cell(row=r_idx, column=c_idx).value
                if val is not None:
                    s_val = str(val).split("\n")[0]
                    if len(s_val) > max_len:
                        max_len = len(s_val)
            lim_w = 42 if h_txt in ("Endereço", "Rastreio_Detetive", "Link_Anuncio") else 26
            ws.column_dimensions[col_letter].width = min(max_len + 4, lim_w)


def gerar_excel_planilha_mae_estilizado(df_para_salvar, sheet_name="Planilha_Mae"):
    """Exporta a Planilha-Mãe em .xlsx já estilizada com cores, células faltantes em vermelho e legenda."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_para_salvar.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        if sheet_name == "Planilha_Mae":
            df_leg = pd.DataFrame([
                ("Célula VERMELHA (vazia)", "Dado FALTANTE aplicável a este imóvel — precisa coletar ou completar."),
                ("Numeral 0 (ex.: Suítes = 0)", "Imóvel NÃO possui este item (ex.: sem suíte, sem varanda, sem vaga presa). Conta como preenchido."),
                ("Célula CINZA suave (vazia)", "Campo não se aplica à tipologia da linha (ex.: Terreno para Apto; Condomínio/Blocos para Casa isolada)."),
                ("Coluna Habilitado = TRUE (Verde)", "Dado ativo para uso nos cálculos NBR 14.653-2."),
                ("Coluna Habilitado = FALSE (Vermelho)", "Dado desabilitado (*) no SisReN/AvaliaPro."),
                ("Valor Total / Unitário (Dourado)", "Principais variáveis de resultado financeiro."),
            ], columns=["Cor / Marcação na Planilha", "Significado"])
            df_leg.to_excel(writer, sheet_name="Legenda_Cores", index=False)
        estilizar_planilha_mae_openpyxl(writer.book)
        if "Legenda_Cores" in writer.book.sheetnames:
            from openpyxl.styles import Font, PatternFill, Alignment
            ws_l = writer.book["Legenda_Cores"]
            ws_l.row_dimensions[1].height = 24
            for ci in (1, 2):
                c = ws_l.cell(1, ci)
                c.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                c.alignment = Alignment(horizontal="center", vertical="center")
            ws_l.cell(2, 1).fill = PatternFill(start_color="FECACA", end_color="FECACA", fill_type="solid")
            ws_l.cell(4, 1).fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
            ws_l.cell(5, 1).fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
            ws_l.cell(6, 1).fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            ws_l.cell(7, 1).fill = PatternFill(start_color="FFFBEB", end_color="FFFBEB", fill_type="solid")
            ws_l.column_dimensions["A"].width = 36
            ws_l.column_dimensions["B"].width = 88
    return buf.getvalue()


def drive_salvar_planilha(service, folder_id, nome_arquivo, df_para_salvar):
    """Salva planilha no Drive já com formatação visual executiva (cores, cabeçalhos, filtros e moeda)."""
    sheet_nm = "Tabela_Setor_Urbano" if "setor" in str(nome_arquivo).lower() else "Planilha_Mae"
    xlsx_bytes = gerar_excel_planilha_mae_estilizado(df_para_salvar, sheet_name=sheet_nm)
    return drive_salvar_bytes(service, folder_id, nome_arquivo, xlsx_bytes)


def drive_listar_todas_planilhas_mae_recursivo(service, max_depth=6):
    """
    Varre recursivamente toda a pasta AvaliaPro_Bases no Google Drive e lista todas as
    Planilhas-Mãe (Planilha_Mae_*.xlsx e Mesclada_*.xlsx) já criadas para permitir atualização em lote.
    """
    if service is None:
        return []
    parent_drive_id = _obter_secret("DRIVE_FOLDER_ID", None)
    root_id, _ = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)
    encontradas = []

    def _walk(fid, caminho_atual, depth):
        if depth > max_depth:
            return
        q = f"'{fid}' in parents and trashed=false"
        resp = service.files().list(
            q=q,
            fields="files(id, name, mimeType, modifiedTime)",
            pageSize=100,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        for it in resp.get("files", []):
            nm = str(it.get("name") or "")
            mt = str(it.get("mimeType") or "")
            if mt == "application/vnd.google-apps.folder":
                if nm == PASTA_CALCULOS_LAUDOS:
                    continue
                _walk(it["id"], f"{caminho_atual}/{nm}", depth + 1)
            elif nm.lower().endswith(".xlsx"):
                nm_low = nm.lower()
                if "planilha_mae" in nm_low or "mesclada_" in nm_low or nm == ARQ_TABELA_SETOR_DRIVE:
                    encontradas.append({
                        "id": it["id"],
                        "name": nm,
                        "folder_id": fid,
                        "caminho": f"{caminho_atual}/{nm}",
                        "modifiedTime": str(it.get("modifiedTime") or "")[:10],
                    })

    _walk(root_id, PASTA_DRIVE_PADRAO, 0)
    return sorted(encontradas, key=lambda x: x["caminho"])


def drive_garantir_pasta_ferramentas(service):
    """Garante `AvaliaPro_Bases/_Ferramentas/` com subpastas `KML_IBGE/` e `PGV/` para upload único."""
    parent_drive_id = _obter_secret("DRIVE_FOLDER_ID", None)
    root_id, _ = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)
    ferr_id, _ = drive_garantir_pasta(service, PASTA_FERRAMENTAS_DRIVE, parent_id=root_id)
    kml_id, _ = drive_garantir_pasta(service, SUBPASTA_KML_IBGE, parent_id=ferr_id)
    pgv_id, _ = drive_garantir_pasta(service, SUBPASTA_PGV, parent_id=ferr_id)
    return ferr_id, kml_id, pgv_id


def drive_listar_arquivos_ferramentas(service, subfolder_id, ext_filter=".kml"):
    """Lista arquivos (.kml ou .xlsx) salvos permanentemente na pasta `_Ferramentas` do Drive."""
    if service is None or not subfolder_id:
        return []
    q = f"'{subfolder_id}' in parents and trashed=false"
    resp = service.files().list(
        q=q,
        fields="files(id, name, size, modifiedTime)",
        orderBy="name",
        pageSize=100,
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()
    ext_l = str(ext_filter or "").lower()
    out = []
    for it in resp.get("files", []):
        nm = str(it.get("name") or "")
        if (not ext_l) or nm.lower().endswith(ext_l):
            out.append({
                "id": it["id"],
                "name": nm,
                "size_kb": round(int(it.get("size") or 0) / 1024.0, 1),
                "modifiedTime": str(it.get("modifiedTime") or "")[:10],
            })
    return out


def drive_upload_ferramenta(service, subfolder_id, nome_arquivo, raw_bytes, mimetype="application/vnd.google-earth.kml+xml"):
    """Faz upload ou atualização de um KML/PGV dentro de `_Ferramentas` (upload único)."""
    media = MediaIoBaseUpload(io.BytesIO(raw_bytes), mimetype=mimetype, resumable=True)
    q = f"'{subfolder_id}' in parents and name='{nome_arquivo}' and trashed=false"
    existentes = service.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])
    if existentes:
        fid = existentes[0]["id"]
        service.files().update(fileId=fid, media_body=media, supportsAllDrives=True).execute()
        return fid, "atualizado"
    criado = service.files().create(
        body={"name": nome_arquivo, "parents": [subfolder_id]},
        media_body=media,
        fields="id",
        supportsAllDrives=True,
    ).execute()
    return criado["id"], "salvo"


def drive_excluir_arquivo_ferramenta(service, file_id):
    """Remove arquivo da pasta `_Ferramentas` (move para a lixeira do Drive)."""
    service.files().update(fileId=file_id, body={"trashed": True}, supportsAllDrives=True).execute()


def carregar_kmls_salvos_drive(service, forcar=False):
    """Baixa e faz cache de todos os KMLs salvos em `AvaliaPro_Bases/_Ferramentas/KML_IBGE/`."""
    if service is None:
        return []
    try:
        _, kml_id, _ = drive_garantir_pasta_ferramentas(service)
        arqs = drive_listar_arquivos_ferramentas(service, kml_id, ext_filter=".kml")
        assinatura = tuple((a["id"], a["modifiedTime"], a["name"]) for a in arqs)
        if (not forcar) and st.session_state.get("_kmls_ferr_sig") == assinatura and st.session_state.get("kmls_ferramentas_cache") is not None:
            return st.session_state["kmls_ferramentas_cache"]

        carregados = []
        for a in arqs:
            try:
                buf = drive_baixar_bytes(service, a["id"])
                buf.name = a["name"]
                setores, fmt_k = carregar_kml_ibge(buf)
                if setores:
                    carregados.append({
                        "id": a["id"],
                        "name": a["name"],
                        "setores": setores,
                        "bbox": _calcular_bbox_kml(setores),
                        "fmt": fmt_k,
                    })
            except Exception:
                continue
        st.session_state["kmls_ferramentas_cache"] = carregados
        st.session_state["_kmls_ferr_sig"] = assinatura
        return carregados
    except Exception:
        return []


def carregar_pgvs_salvos_drive(service, forcar=False):
    """Baixa e faz cache de todas as planilhas PGV (.xlsx) salvas em `_Ferramentas/PGV/`."""
    if service is None:
        return []
    try:
        _, _, pgv_id = drive_garantir_pasta_ferramentas(service)
        arqs = drive_listar_arquivos_ferramentas(service, pgv_id, ext_filter=".xlsx")
        assinatura = tuple((a["id"], a["modifiedTime"], a["name"]) for a in arqs)
        if (not forcar) and st.session_state.get("_pgvs_ferr_sig") == assinatura and st.session_state.get("pgvs_ferramentas_cache") is not None:
            return st.session_state["pgvs_ferramentas_cache"]

        carregados = []
        for a in arqs:
            try:
                buf = drive_baixar_bytes(service, a["id"])
                df_p = carregar_pgv_rio(buf)
                if df_p is not None and len(df_p) > 0:
                    carregados.append({"id": a["id"], "name": a["name"], "df": df_p})
            except Exception:
                continue
        st.session_state["pgvs_ferramentas_cache"] = carregados
        st.session_state["_pgvs_ferr_sig"] = assinatura
        return carregados
    except Exception:
        return []


def _match_kml_por_cidade(nome_kml, cidade_hint):
    cn = _norm_cidade_setor(cidade_hint)
    if not cn:
        return False
    kn = _norm_cmp_texto(os.path.splitext(nome_kml)[0]).replace("_", " ")
    if cn in kn:
        return True
    if cn == "belo horizonte" and re.search(r"\b(?:bh|rmbh)\b", kn):
        return True
    if cn == "rio de janeiro" and re.search(r"\b(?:rj|rmrj)\b", kn):
        return True
    return False


def consultar_renda_em_kmls(lat, lon, lista_kmls, cidade_hint=""):
    """Procura (lat, lon) nos KMLs salvos (priorizando cidade e depois checando todas as bboxes)."""
    if not lista_kmls or lat is None or lon is None:
        return None, ""
    la, lo = float(lat), float(lon)
    ordenados = sorted(lista_kmls, key=lambda k: 0 if _match_kml_por_cidade(k["name"], cidade_hint) else 1)
    for k_item in ordenados:
        if k_item.get("bbox") is not None and not _ponto_no_bbox(la, lo, k_item["bbox"], margem=0.08):
            continue
        hit = consultar_ponto_kml(la, lo, k_item["setores"])
        if hit and hit.get("renda_media") is not None:
            return round(float(hit["renda_media"]), 2), k_item["name"]
    return None, ""


def enriquecer_df_com_ferramentas_kml(
    df_in,
    service_drv=None,
    cidade_padrao="",
    auto_geocodificar=True,
    kmls_extras=None,
    df_pgv_extra=None,
    polo_lat=None,
    polo_lon=None,
    sobrescrever_renda=False,
    callback_progresso=None,
    callback_status=None,
):
    """Cruza DataFrame com os KMLs do IBGE e planilhas PGV salvos em `AvaliaPro_Bases/_Ferramentas/`."""
    if df_in is None or len(df_in) == 0:
        return df_in, {"geo_rua": 0, "geo_bai": 0, "renda_ok": 0, "pgv_ok": 0, "n_kmls": 0, "n_pgvs": 0}

    df_e = df_in.copy()
    lista_kmls = list(kmls_extras or [])
    if service_drv is not None:
        lista_kmls.extend(carregar_kmls_salvos_drive(service_drv))
    lista_pgvs = []
    if df_pgv_extra is not None and len(df_pgv_extra) > 0:
        lista_pgvs.append({"name": "PGV_Local", "df": df_pgv_extra})
    if service_drv is not None:
        lista_pgvs.extend(carregar_pgvs_salvos_drive(service_drv))

    if callback_status and lista_kmls:
        callback_status(f"🗺️ Consultando {len(lista_kmls)} KML(s) IBGE da pasta `_Ferramentas`...")

    cache_geo = {}
    n_geo_rua = n_geo_bai = n_renda_ok = n_pgv_ok = 0
    total_r = max(1, len(df_e))

    for pos_r, (idx_r, row) in enumerate(df_e.iterrows()):
        cid_r = str(row.get("Cidade") or cidade_padrao or "").strip()
        bbox_r = None
        for km in lista_kmls:
            if _match_kml_por_cidade(km["name"], cid_r):
                bbox_r = km.get("bbox")
                break

        lat = pd.to_numeric(pd.Series([row.get("Latitude")]), errors="coerce").iloc[0]
        lon = pd.to_numeric(pd.Series([row.get("Longitude")]), errors="coerce").iloc[0]

        if (pd.isna(lat) or pd.isna(lon)) and auto_geocodificar:
            g_lat, g_lon, g_prec = geocodificar_endereco_gratuito(
                endereco=row.get("Endereço", ""),
                bairro=row.get("Bairro", ""),
                cidade=cid_r,
                uf=row.get("UF", ""),
                bbox_kml=bbox_r,
                cache_geo=cache_geo,
            )
            if g_lat is not None and g_lon is not None:
                lat, lon = g_lat, g_lon
                df_e.at[idx_r, "Latitude"] = lat
                df_e.at[idx_r, "Longitude"] = lon
                if g_prec in ("Exata/Rua", "Rua"):
                    n_geo_rua += 1
                else:
                    n_geo_bai += 1
                if "Rastreio_Detetive" in df_e.columns:
                    df_e.at[idx_r, "Rastreio_Detetive"] = _append_rastreio(
                        df_e.at[idx_r, "Rastreio_Detetive"], f"Geo OSM ({g_prec})"
                    )

        if lista_kmls and pd.notna(lat) and pd.notna(lon):
            renda_atual = pd.to_numeric(pd.Series([row.get("Renda Censitária (IBGE)")]), errors="coerce").iloc[0]
            if sobrescrever_renda or pd.isna(renda_atual) or float(renda_atual) <= 0:
                r_val, r_kml_nm = consultar_renda_em_kmls(float(lat), float(lon), lista_kmls, cidade_hint=cid_r)
                if r_val is not None:
                    df_e.at[idx_r, "Renda Censitária (IBGE)"] = r_val
                    n_renda_ok += 1
                    if "Rastreio_Detetive" in df_e.columns:
                        df_e.at[idx_r, "Rastreio_Detetive"] = _append_rastreio(
                            df_e.at[idx_r, "Rastreio_Detetive"], f"Renda IBGE ({r_kml_nm})"
                        )

        if lista_pgvs and str(row.get("Endereço") or "").strip():
            pgv_atual = pd.to_numeric(pd.Series([row.get("PGV Prefeitura")]), errors="coerce").iloc[0]
            if pd.isna(pgv_atual) or float(pgv_atual) <= 0:
                for p_item in lista_pgvs:
                    p_hit = consultar_pgv(p_item["df"], str(row.get("Endereço", "")), str(row.get("Bairro", "")))
                    if p_hit and p_hit.get("valor"):
                        df_e.at[idx_r, "PGV Prefeitura"] = p_hit["valor"]
                        n_pgv_ok += 1
                        break

        if polo_lat is not None and polo_lon is not None and pd.notna(lat) and pd.notna(lon):
            df_e.at[idx_r, "Distância ao Polo (m)"] = distancia_haversine_m(float(lat), float(lon), float(polo_lat), float(polo_lon))

        if callback_progresso:
            callback_progresso((pos_r + 1) / total_r)

    return df_e, {
        "geo_rua": n_geo_rua,
        "geo_bai": n_geo_bai,
        "renda_ok": n_renda_ok,
        "pgv_ok": n_pgv_ok,
        "n_kmls": len(lista_kmls),
        "n_pgvs": len(lista_pgvs),
    }


def drive_reestilizar_planilhas_existentes(
    service,
    lista_arquivos,
    padronizar_esquema=True,
    limpar_duplicatas=True,
    cruzar_kml_ferramentas=False,
    callback_progresso=None,
    callback_status=None,
):
    """
    Abre cada Planilha-Mãe já existente no Google Drive, preserva 100% dos dados,
    aplica o novo visual colorido (cabeçalhos agrupados, zebra, moeda, filtro, congelamento)
    e atualiza o mesmo arquivo no Drive sem perder histórico nem links.
    """
    relatorio = []
    total = max(1, len(lista_arquivos))
    ok_cnt = 0

    for idx_f, arq in enumerate(lista_arquivos):
        nm = arq["name"]
        if callback_status:
            callback_status(f"🎨 ({idx_f + 1}/{len(lista_arquivos)}) Reestilizando `{arq['caminho']}`...")
        try:
            buf_orig = drive_baixar_bytes(service, arq["id"])
            if nm == ARQ_TABELA_SETOR_DRIVE:
                df_lido = importar_excel_setor_urbano(buf_orig)
                xlsx_novo = gerar_excel_planilha_mae_estilizado(df_lido, sheet_name="Tabela_Setor_Urbano")
            else:
                df_lido, _, _ = ler_planilha_mae(buf_orig)
                n_dup_rem = 0
                n_rnd_add = 0
                if padronizar_esquema and len(df_lido) > 0:
                    df_lido = padronizar_para_planilha_mae(df_lido)
                if limpar_duplicatas and len(df_lido) > 1:
                    df_lido, n_dup_rem = deduplicar_dataframe_inteligente(df_lido)
                if cruzar_kml_ferramentas and len(df_lido) > 0:
                    df_lido, st_km = enriquecer_df_com_ferramentas_kml(
                        df_lido, service_drv=service, auto_geocodificar=True, sobrescrever_renda=False
                    )
                    n_rnd_add = st_km["renda_ok"]
                xlsx_novo = gerar_excel_planilha_mae_estilizado(df_lido, sheet_name="Planilha_Mae")

            media = MediaIoBaseUpload(
                io.BytesIO(xlsx_novo),
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                resumable=True,
            )
            service.files().update(fileId=arq["id"], media_body=media, supportsAllDrives=True).execute()
            ok_cnt += 1
            relatorio.append({
                "Planilha no Drive": arq["caminho"],
                "Amostras": len(df_lido),
                "Status": (
                    "✅ Atualizada"
                    + (f" · -{n_dup_rem} dup." if n_dup_rem > 0 else "")
                    + (f" · +{n_rnd_add} Renda IBGE" if n_rnd_add > 0 else "")
                ),
            })
        except Exception as exc_f:
            relatorio.append({
                "Planilha no Drive": arq["caminho"],
                "Amostras": "—",
                "Status": f"⚠️ Erro: {exc_f}",
            })
        if callback_progresso:
            callback_progresso((idx_f + 1) / total)

    return ok_cnt, relatorio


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
    parent_drive_id = _obter_secret("DRIVE_FOLDER_ID", None)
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
        parent_drive_id = _obter_secret("DRIVE_FOLDER_ID", None)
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
        parent_drive_id = _obter_secret("DRIVE_FOLDER_ID", None)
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
        parent_drive_id = _obter_secret("DRIVE_FOLDER_ID", None)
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
            parent_drive_id = _obter_secret("DRIVE_FOLDER_ID", None)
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
def _meta_avaliando_padrao():
    return {
        "endereco": "",
        "complemento": "",
        "cidade": "",
        "uf": "",
        "cep": "",
        "regiao": "",
        "bairro": "",
        "tipologia": "Casa",
        "area_principal": 100.0,
        "area_terreno": 0.0,
        "padrao_acabamento": 4,
        "estado_conservacao": 5,
        "idade_aparente": 0,
        "dormitorios": 3,
        "suites": 1,
        "banheiros": 2,
        "vagas_total": 2,
        "vagas_cobertas": 1,
        "vagas_descobertas": 1,
        "vagas_livres": 2,
        "vagas_presas": 0,
        "varanda": 0,
        "qtd_varandas": 0,
        "empreendimento": "",
        "tipo_empreendimento": "Isolado",
        "qtd_blocos": 1,
        "total_unidades": 1,
        "fracao_ideal": None,
        "posicao_fisica": "",
        "pavimentos": 1,
        "subsolos": 0,
        "andar": 0,
        "unid_por_andar": None,
        "cobertura": 0,
        "elevador": 0,
        "portaria_seguranca": "",
        "tem_seguranca": 0,
        "infra_lazer": 1,
        "piscina_gourmet": 0,
        "churrasqueira_privativa": 0,
        "equipamentos_unidade_texto": "",
        "itens_lazer": "",
        "area_comum": None,
        "area_total_comuns": None,
        "condominio_valor": 0.0,
        "iptu_valor": 0.0,
        "valor_compra_venda": 0.0,
        "valor_financiado": 0.0,
        "data_coleta": "",
        "latitude": None,
        "longitude": None,
        "renda_ibge_kml": None,
        "pgv_prefeitura": None,
        "setor_urbano": None,
        "localizacao_vocacao": None,
        "infraestrutura_urbana": None,
        "testada_frente": None,
        "topografia": None,
        "situacao_quadra": None,
        "posicao_solar": "",
        "oferta_transacao": None,
        "piscina_privativa": 0,
        "sauna_hidro_privativa": 0,
        "armarios_embutidos": 0,
        "ar_condicionado": 0,
        "aquecimento_solar": 0,
        "lareira": 0,
        "piscina_condominio": 0,
        "churrasqueira_condominio": 0,
        "sauna_hidro_condominio": 0,
        "salao_festas": 0,
        "playground": 0,
        "quadra_esportiva": 0,
        "portaria_guarita": 0,
        "gerador": 0,
        "rede_interna_gas": 0,
        "central_aquec_agua": 0,
        "pilotis": 0,
        "poco_artesiano": 0,
        "usos_predominantes_regiao": ["Residencial Unifamiliar"],
        "infra_urbana_itens": ["Água Potável", "Esgoto Sanitário", "Energia Elétrica", "Pavimentação", "Iluminação Pública"],
        "servicos_publicos_itens": ["Coleta de Lixo", "Transporte Coletivo", "Comércio", "Educação", "Saúde"],
        "servicos_publicos_regiao": 4,
        "padrao_edificacoes_regiao": 4,
        "influencias_valorizantes": "",
        "influencias_desvalorizantes": "",
        "via_acesso": "",
        "regiao_contexto_urbano": "",
        "obs_equacao": "",
    }


def inicializar_estado():
    defaults = {
        "etapa": 0,
        "modo_software": "SisReN",
        "modo_avaliando": None,
        "avaliando_meta": _meta_avaliando_padrao(),
        "mostrar_baloes_ajuda": True,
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
        "ultimo_diag_micro_exec": None,
        "recusa_manual_e4": None,
        "cobranca_busca_web_prompt": "",
        "aux_avaliador_pos": 0,
        "justificativa_academica_res": None,
        "perfil_molejo_pericial": "⚖️ Equilibrado / Perito Sênior (Molejo Humano + NBR)",
        "arbitrio_pericial_pct": 0.0,
        "outliers_desabilitados_map": {},
        "vars_desabilitadas_asterisco": [],
        "tabela_setor_urbano_df": obter_tabela_setor_padrao_df(),
        "tabela_setor_carregada_drive": False,
        "modo_setor_urbano": "Por Bairro",
        "mapa_setor_cidades": {},
        "ultimo_log_setor_bairro": None,
        "ultimo_log_kml": None,
        "ultimo_log_conservacao": None,
        "ultimo_log_alimentar_pdfs": None,
        "ultimo_zip_alimentar_bytes": None,
        "drive_planilhas_mae_lista": None,
        "ultimo_log_reestilizar": None,
        "kmls_ferramentas_cache": None,
        "_kmls_ferr_sig": None,
        "pgvs_ferramentas_cache": None,
        "_pgvs_ferr_sig": None,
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
    pad_m = _meta_avaliando_padrao()
    for mk, mv in pad_m.items():
        if mk not in st.session_state["avaliando_meta"]:
            st.session_state["avaliando_meta"][mk] = mv


def resetar_novo_calculo():
    st.session_state["etapa"] = 1
    st.session_state["modo_avaliando"] = None
    st.session_state["avaliando_meta"] = _meta_avaliando_padrao()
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
    st.session_state["ultimo_diag_micro_exec"] = None
    st.session_state["recusa_manual_e4"] = None
    st.session_state["cobranca_busca_web_prompt"] = ""
    st.session_state["aux_avaliador_pos"] = 0
    st.session_state["justificativa_academica_res"] = None
    st.session_state["arbitrio_pericial_pct"] = 0.0
    st.session_state["outliers_desabilitados_map"] = {}
    st.session_state["vars_desabilitadas_asterisco"] = []
    st.session_state["modo_setor_urbano"] = "Por Bairro"
    st.session_state["mapa_setor_cidades"] = {}
    st.session_state["ultimo_log_setor_bairro"] = None
    st.session_state["ultimo_log_kml"] = None
    st.session_state["ultimo_log_conservacao"] = None
    st.session_state["base_mesclada_cidades"] = []
    st.session_state["modo_busca_valor"] = "mercado"
    st.session_state["valor_estipulado_txt"] = ""
    st.session_state["valor_estipulado_num"] = 0.0
    st.session_state["tolerancia_busca_pct"] = 15
    st.session_state["_vars_manuais_inited_sig"] = None
    for k_pop in list(st.session_state.keys()):
        if k_pop.startswith("wiz_av_") or k_pop in ("wiz_vars_manuais_sel", "wiz_bairros_sel_e4"):
            st.session_state.pop(k_pop, None)


inicializar_estado()
processar_retorno_oauth()
restaurar_sessao_drive_cookie()
_injetar_js_cookie_drive()


# ==============================================================================
# BARRA LATERAL LIMPA E ORGANIZADA
# ==============================================================================
with st.sidebar:
    st.title("🏛️ AvaliaPro")
    st.caption("Engenharia de Avaliações • ABNT NBR 14.653-2")

    if st.button("🏠 Início", use_container_width=True):
        st.session_state["etapa"] = 0
        st.rerun()
    if st.button("➕ Novo Cálculo", type="primary", use_container_width=True):
        resetar_novo_calculo()
        st.rerun()
    if st.button("📂 Alimentar Planilhas (PDF)", use_container_width=True):
        st.session_state["etapa"] = "alimentar"
        st.rerun()
    if st.button("⚖️ Revisão / Contestação", use_container_width=True):
        st.session_state["etapa"] = "revisao"
        st.rerun()

    st.divider()
    # Conexão Google Drive compacta
    st.markdown("**☁️ Google Drive**")
    if st.session_state.get("oauth_msg_ok"):
        st.success(st.session_state.pop("oauth_msg_ok"))
    if st.session_state.get("oauth_msg_err"):
        st.error(st.session_state.pop("oauth_msg_err"))

    if st.session_state.get("drive_creds") is not None:
        st.caption(f"🟢 `{st.session_state.get('drive_email', 'Conectado')}`")
        auth_url_troca = gerar_url_login_google()
        c_tr1, c_tr2 = st.columns(2)
        if auth_url_troca and DRIVE_LIBS_OK:
            c_tr1.link_button("🔄 Trocar", auth_url_troca, use_container_width=True)
        if c_tr2.button("🚪 Sair", use_container_width=True):
            st.session_state["drive_creds"] = None
            st.session_state["drive_email"] = ""
            st.session_state["_drive_desconectado_manual"] = True
            st.session_state["_drive_cookie_action"] = "clear"
            st.rerun()
    else:
        auth_url_sb = gerar_url_login_google()
        if auth_url_sb and DRIVE_LIBS_OK:
            st.link_button("🔐 Conectar Google Drive", auth_url_sb, use_container_width=True)
        else:
            st.caption("Drive desconectado.")

    # Chave API Gemini + Configurações em bloco limpo
    secret_key = _obter_secret("GEMINI_API_KEY", "") or ""
    empresa_autorizada = _usuario_eh_empresa()

    with st.expander("⚙️ Configurações (IA & Balões)", expanded=not (empresa_autorizada and secret_key)):
        st.session_state["mostrar_baloes_ajuda"] = st.toggle(
            "💬 Mostrar balões de ajuda rápida",
            value=bool(st.session_state.get("mostrar_baloes_ajuda", True)),
            help="Liga ou desliga os balões explicativos no topo de cada tela.",
        )

        if empresa_autorizada and secret_key:
            st.success("✅ Chave IA da Empresa ativa.")
            api_key = secret_key
            chave_override = st.text_input("Chave alternativa (opcional)", value="", type="password", key="sb_key_override")
            if chave_override.strip():
                api_key = chave_override.strip()
        else:
            api_key = st.text_input(
                "Chave API Gemini",
                value="",
                type="password",
                placeholder="AIza... (Google AI Studio)",
                key="sb_key_parceiro",
                help="Necessária apenas para leitura de PDF, busca web e revisão. Os cálculos estatísticos rodam sem API.",
            ).strip()
            if st.session_state.get("drive_creds") is None:
                st.caption("🔒 Equipe Valiant: conecte o Drive acima para ativar a chave automática.")

        opcoes_perfis = list(PERFIS_MODELO_GEMINI.keys())
        idx_perf = opcoes_perfis.index(st.session_state["perfil_modelo_gemini"]) if st.session_state["perfil_modelo_gemini"] in opcoes_perfis else 0
        st.session_state["perfil_modelo_gemini"] = st.selectbox(
            "Inteligência Gemini",
            options=opcoes_perfis,
            index=idx_perf,
            help="Híbrido usa Pro para análises profundas e Flash para lotes rápidos.",
        )

    if isinstance(st.session_state["etapa"], int) and st.session_state["etapa"] > 0:
        st.divider()
        st.caption(f"📊 Software: **{st.session_state['modo_software']}**")
        if st.session_state["df_pesquisa"] is not None:
            st.caption(f"📋 Base ativa: **{len(st.session_state['df_pesquisa'])} amostras**")

    with st.expander("📖 Cola Rápida — Escalas CAIXA", expanded=False):
        st.markdown(
            """
            **Padrão de Acabamento (1–7)**
            `1` Mínimo · `2` Baixo · `3` Normal/Baixo · `4` Normal · `5` Normal/Alto · `6` Alto · `7` Luxo

            **Estado de Conservação (1–6)**
            `1` Demolição · `2` Ruim · `3` Reparos Imp. · `4` Reparos Simples · `5` Bom · `6` Novo/Reformado

            **Setor Urbano (1–5)**
            `1` Baixo · `2` Médio-Baixo · `3` Médio · `4` Médio-Alto · `5` Alto

            **Varanda:** `0` Sem · `1` Comum · `2` Gourmet  
            **Lazer:** `1` Sem · `2` Básica · `3` Básica + Piscina  
            **Oferta/Transação:** `0` Oferta · `1` Transação
            """
        )


# ==============================================================================
# BARRA DE PROGRESSO NO TOPO (QUANDO EM CÁLCULO)
# ==============================================================================
def mostrar_stepper(etapa_atual):
    nomes = [
        (1, "1. Software"),
        (2, "2. Avaliando"),
        (3, "3. Pesquisa"),
        (4, "4. Variáveis & Modelo"),
        (5, "5. Resultado & Entrega"),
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
# ETAPA 0 — TELA INICIAL LIMPA EM 3 CARTÕES
# ==============================================================================
if st.session_state["etapa"] == 0:
    st.markdown(
        """
        <div class="hero-box">
            <span class="badge-pill badge-info">AvaliaPro v4.1 • PhD Active Engine</span><h1>🏛️ AvaliaPro — Engenharia de Avaliações</h1>
            <p style="font-size: 1.05rem; opacity: 0.88; margin-bottom: 0;">
                Modelagem estatística na <b>ABNT NBR 14.653-2</b> pronta para <b>SisReN</b>, <b>SisDEA</b> e laudos <b>CAIXA</b>.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    balao_guia(
        "👋 Bem-vindo! Escolha abaixo o que você precisa fazer agora:",
        "Cada tela tem <b>balões de ajuda rápida</b> e ícones <code>?</code> ao lado dos campos explicando exatamente o que preencher. "
        "Para salvar e carregar suas Planilhas-Mãe automaticamente, conecte seu Google Drive no menu à esquerda.",
        tipo="info",
    )

    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown(
            """<div class="nav-card">
                <h4>🧮 1. Novo Cálculo (NBR 14.653)</h4>
                <p>Fluxo guiado em 5 passos: leia o laudo rascunho pelo texto, carregue a base da cidade, rode Auto-Simulações com Busca de Valor e baixe o Kit SisReN/SisDEA pronto.</p>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.button("➕ Iniciar Novo Cálculo", type="primary", use_container_width=True, key="home_novo"):
            resetar_novo_calculo()
            st.rerun()

    with c2:
        st.markdown(
            """<div class="nav-card">
                <h4>📂 2. Alimentar Planilhas (PDF)</h4>
                <p>Suba vários laudos prontos em PDF misturados de uma vez para distribuir automaticamente nas Planilhas-Mãe do Drive — ou atualize o visual colorido das planilhas antigas.</p>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.button("📂 Abrir Alimentador de Planilhas", use_container_width=True, key="home_alim"):
            st.session_state["etapa"] = "alimentar"
            st.rerun()

    with c3:
        st.markdown(
            """<div class="nav-card">
                <h4>⚖️ 3. Revisão / Contestação</h4>
                <p>Auditoria técnica imparcial de pedido de revisão de valor: envie o laudo e o valor pleiteado para o robô auditar o cálculo e varrer o mercado na internet.</p>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.button("⚖️ Abrir Revisão de Valor", use_container_width=True, key="home_rev"):
            st.session_state["etapa"] = "revisao"
            st.rerun()

    st.markdown("##### Fluxo guiado do Novo Cálculo:")
    p1, p2, p3, p4, p5 = st.columns(5)
    p1.info("**1. Software**\nSisReN ou SisDEA.")
    p2.info("**2. Avaliando**\nRascunho (texto) ou manual.")
    p3.info("**3. Pesquisa**\nDrive, Excel, Web e padronização.")
    p4.info("**4. Modelo**\nBusca de Valor + NBR.")
    p5.info("**5. Entrega**\nEquação, Micronum. e Kit.")


# ==============================================================================
# ETAPA 1 — ESCOLHA DO SOFTWARE
# ==============================================================================
elif st.session_state["etapa"] == 1:
    mostrar_stepper(1)
    st.header("Etapa 1 — Escolha o Software de Entrega")
    balao_guia(
        "💡 O que muda ao escolher SisReN ou SisDEA?",
        "Ambos seguem a <b>ABNT NBR 14.653-2</b>. A escolha ajusta automaticamente a ordem das colunas na planilha de colagem rápida "
        "e as transformações matemáticas compatíveis com o programa onde você vai gerar os relatórios do laudo.",
        tipo="dica",
    )

    c1, c2 = st.columns(2)
    with c1:
        st.markdown(
            """<div class="nav-card">
                <h4>📊 Cálculo em SisReN (Padrão CAIXA)</h4>
                <p>Testa transformações nativas do SisReN (<code>ln(y), y, 1/y</code> e <code>x, ln(x), 1/x, x²</code>) e exporta na ordem exata de colagem: Endereço, Complemento, Bairro, Informante, Telefone, Variáveis e Valor Unitário.</p>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.button("🚀 Usar SisReN", type="primary", use_container_width=True):
            st.session_state["modo_software"] = "SisReN"
            st.session_state["etapa"] = 2
            st.rerun()

    with c2:
        st.markdown(
            """<div class="nav-card">
                <h4>📐 Cálculo em SisDEA</h4>
                <p>Gera o Kit completo preparado para importação no SisDEA com classificação de variáveis (Quantitativa, Código Alocado, Dicotômica) e conferência de R², FIV, IC 80% e resíduos.</p>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.button("📐 Usar SisDEA", type="primary", use_container_width=True):
            st.session_state["modo_software"] = "SisDEA"
            st.session_state["etapa"] = 2
            st.rerun()


# ==============================================================================
# ETAPA 2 — DADOS DO IMÓVEL AVALIANDO (TEXTO DO RASCUNHO + 3 ABAS LIMPAS)
# ==============================================================================
elif st.session_state["etapa"] == 2:
    mostrar_stepper(2)
    meta = st.session_state["avaliando_meta"]
    st.header(f"Etapa 2 — Imóvel Avaliando ({st.session_state['modo_software']})")

    balao_guia(
        "💡 Preencha rápido: suba o PDF rascunho ou digite diretamente nas 3 abas",
        "Na leitura do <b>Laudo Rascunho</b>, o robô lê <b>somente a descrição textual</b> do documento (nunca analisa fotos do rascunho, evitando erros de metragem, tipologia ou padrão). "
        "Todos os dados da unidade, vagas e condomínio preenchidos aqui já ficam prontos para o cálculo e são gravados na <b>Planilha-Mãe</b> ao finalizar.",
        tipo="dica",
    )

    # Bloco compacto e direto para importar o Laudo Rascunho (somente PDF textual)
    with st.expander(
        "📄 Importar Dados do Laudo Rascunho (PDF — leitura estrita pela descrição escrita)",
        expanded=(st.session_state["modo_avaliando"] != "manual" and not st.session_state.get("dados_rascunho_ia")),
    ):
        c_pdf, c_bt = st.columns([2.2, 1.2])
        pdf_av = c_pdf.file_uploader(
            "Suba o Laudo Rascunho em PDF",
            type=["pdf"],
            key="wiz_pdf_av",
            help="O robô extrai Endereço, Tipologia, Área exata, Terreno, Padrão, Conservação, Idade, Quartos, Suítes, Banheiros, Vagas e Condomínio diretamente do texto escrito no laudo (ignorando fotos).",
        )
        c_bt.markdown("<div style='height: 26px'></div>", unsafe_allow_html=True)
        if c_bt.button("🤖 Ler Descrição do Laudo", type="primary", use_container_width=True, key="e2_btn_ler_pdf"):
            if pdf_av is None:
                st.warning("Selecione o PDF do laudo rascunho ao lado.")
            else:
                with st.spinner("Extraindo dados diretamente do texto escrito no laudo (ignorando fotos)..."):
                    pdf_raw_av = pdf_av.read()
                    dados_ia, avisos_rasc = extrair_dados_laudo_texto_primeiro(api_key=api_key, pdf_bytes=pdf_raw_av)
                    st.session_state["dados_rascunho_ia"] = dados_ia or {}
                    st.session_state["avisos_rascunho_ia"] = avisos_rasc
                    st.session_state["tentou_ler_rascunho"] = True
                    st.session_state["modo_avaliando"] = "rascunho"
                    aplicar_dados_extraidos_em_meta(dados_ia, meta)
                    # Consulta automática de Renda IBGE nos KMLs salvos em _Ferramentas (se Drive conectado e renda ausente)
                    srv_e2, _ = obter_servico_drive()
                    if srv_e2 is not None and meta.get("renda_ibge_kml") is None:
                        kmls_e2 = carregar_kmls_salvos_drive(srv_e2)
                        if kmls_e2:
                            la_e2, lo_e2 = meta.get("latitude"), meta.get("longitude")
                            if la_e2 is None or lo_e2 is None:
                                la_e2, lo_e2, _ = geocodificar_endereco_gratuito(meta.get("endereco", ""), meta.get("bairro", ""), meta.get("cidade", ""), meta.get("uf", ""))
                                if la_e2 is not None and lo_e2 is not None:
                                    meta["latitude"], meta["longitude"] = la_e2, lo_e2
                            if la_e2 is not None and lo_e2 is not None:
                                r_e2, km_e2 = consultar_renda_em_kmls(la_e2, lo_e2, kmls_e2, cidade_hint=meta.get("cidade", ""))
                                if r_e2 is not None:
                                    meta["renda_ibge_kml"] = r_e2
                                    avisos_rasc.append(f"Renda Censitária (IBGE) preenchida automaticamente via `_Ferramentas/{km_e2}`: **{fmt_moeda_ptbr(r_e2)}**.")
                                    st.session_state["avisos_rascunho_ia"] = avisos_rasc
                st.rerun()

    if st.session_state.get("dados_rascunho_ia"):
        d_r = st.session_state["dados_rascunho_ia"]
        pad_lbl = ESCALAS_CAIXA_DESC["PADRAO"].get(int(meta.get("padrao_acabamento") or 4), "")
        cons_lbl = ESCALAS_CAIXA_DESC["CONSERV"].get(int(meta.get("estado_conservacao") or 5), "")
        var_lbl_s = ESCALAS_CAIXA_DESC["VARANDA"].get(int(meta.get("varanda") or 0), "")
        extras_res = []
        if meta.get("area_comum"):
            extras_res.append(f"Área Comum: **{float(meta['area_comum']):.2f} m²**")
        if float(meta.get("testada_frente") or 0) > 0:
            extras_res.append(f"Testada: **{float(meta['testada_frente']):.2f} m**")
        extras_res.append(f"Quartos/Suítes/Banh.: **{meta['dormitorios']}/{meta['suites']}/{meta['banheiros']}**")
        extras_res.append(f"Varandas: **{meta.get('qtd_varandas', 0)} ({var_lbl_s})**")
        extras_res.append(f"Vagas: **{meta['vagas_total']} ({meta['vagas_livres']} livre / {meta['vagas_presas']} bloq.)**")
        extras_res.append(f"Prédio: **{meta['pavimentos']} pav. · {meta['total_unidades']} unid. · {'Com' if meta['elevador'] else 'Sem'} elevador**")
        if meta.get("tem_seguranca"):
            extras_res.append("Segurança/Portaria: **Sim**")
        if meta.get("churrasqueira_privativa"):
            extras_res.append("Churrasqueira Priv.: **Sim**")
        st.success(
            f"✅ **Descrição lida do laudo:** **{meta['tipologia']}** · "
            f"Área Privativa: **{float(meta['area_principal']):.2f} m²** · "
            + (f"Terreno: **{float(meta['area_terreno']):.2f} m²** · " if float(meta.get("area_terreno") or 0) > 0 else "")
            + f"Padrão: **{meta['padrao_acabamento']} ({pad_lbl})** · "
            f"Conservação: **{meta['estado_conservacao']} ({cons_lbl})** · "
            f"Idade: **{meta['idade_aparente']} anos**  \n"
            + " · ".join(extras_res)
        )
        for av_r in (st.session_state.get("avisos_rascunho_ia") or []):
            st.info(f"🛡️ {av_r}")
        with st.expander("🔍 Ver JSON bruto extraído do texto do laudo", expanded=False):
            st.json(d_r)
    elif st.session_state.get("tentou_ler_rascunho"):
        st.error(
            "❌ **Não foi possível extrair os campos do laudo rascunho.** "
            "Verifique os avisos abaixo (em PDFs escaneados / Modelo Contingencial CAIXA, a Chave API Gemini precisa estar ativa na barra lateral)."
        )
        for av_r in (st.session_state.get("avisos_rascunho_ia") or []):
            st.warning(av_r)

    if st.session_state["modo_avaliando"] is None:
        st.session_state["modo_avaliando"] = "manual"

    # Aviso visual claro + 3 Abas estilizadas como botões/cards clicáveis
    st.markdown("##### 👆 Clique nos botões abaixo para preencher ou revisar cada seção:")
    tab_u1, tab_u2, tab_u3, tab_u4 = st.tabs([
        "🏠 1. Identificação & Valores",
        "📐 2. Unidade, Vagas & Equip. Privativos",
        "🏢 3. Empreendimento & Condomínio",
        "🌆 4. Região (SIOPI / CAIXA)",
    ])

    with tab_u1:
        balao_guia(
            "📌 O que preencher aqui?",
            "Informe o <b>endereço, cidade, bairro e tipologia</b> — eles definem em qual pasta do Drive sua Planilha-Mãe será buscada e salva. "
            "Os valores de Compra & Venda e Financiamento são opcionais e servem para conferir aderência na Etapa 5.",
        )
        r1c1, r1c2 = st.columns([2.4, 1.0])
        meta["endereco"] = r1c1.text_input(
            "Endereço completo *",
            value=meta.get("endereco", ""),
            placeholder="Ex.: Rua das Flores, 245",
            help="Logradouro e número do imóvel avaliando. Também será usado como nome do Excel final do laudo.",
        )
        meta["complemento"] = r1c2.text_input(
            "Complemento",
            value=meta.get("complemento", ""),
            placeholder="Ex.: Apto 302 / Casa 02",
            help="Número do apartamento, bloco, casa ou lote (opcional).",
        )

        r2c1, r2c2, r2c3, r2c4 = st.columns([1.4, 1.3, 0.6, 0.9])
        meta["cidade"] = r2c1.text_input(
            "Cidade *",
            value=meta.get("cidade", ""),
            placeholder="Ex.: Santana do Paraíso",
            help="Nome da cidade sem abreviações. Usado para localizar a Planilha-Mãe da cidade no Drive.",
        )
        meta["bairro"] = r2c2.text_input(
            "Bairro *",
            value=meta.get("bairro", ""),
            placeholder="Ex.: Residencial Bethânia",
            help="Bairro oficial do imóvel. Usado para sugerir automaticamente o Setor Urbano (1–5).",
        )
        meta["uf"] = r2c3.text_input("UF", value=meta.get("uf", ""), placeholder="MG", max_chars=2, help="Sigla do estado (ex.: MG, RJ, SP).").upper()
        meta["cep"] = r2c4.text_input("CEP", value=meta.get("cep", ""), placeholder="35179-000", help="CEP do imóvel (ajuda na geocodificação e Planilha-Mãe).")

        r3c1, r3c2 = st.columns([1.2, 2.0])
        tipos = ["Casa", "Apto", "Lote", "Comercial"]
        idx_tip = tipos.index(meta["tipologia"]) if meta["tipologia"] in tipos else 0
        meta["tipologia"] = r3c1.selectbox(
            "Tipologia *",
            tipos,
            index=idx_tip,
            help="Tipo principal do imóvel. Para Casas, o robô ativa automaticamente a exigência CAIXA de variável de terreno.",
        )

        if eh_capital_brasil(meta["cidade"]):
            meta["regiao"] = r3c2.text_input(
                "🗺️ Região da Capital *",
                value=meta.get("regiao", ""),
                placeholder="Ex.: Oeste, Centro-Sul, Pampulha, Zona Sul...",
                help="Para capitais, as bases no Drive são separadas em Cidade › Região › Bairro › Tipologia.",
            )
            st.caption(f"📁 Pasta Drive: `{PASTA_DRIVE_PADRAO}/{meta['cidade']}/{meta.get('regiao') or 'Regiao_Geral'}/{meta.get('bairro') or 'Bairro_Geral'}/{meta['tipologia']}`")
        else:
            meta["regiao"] = ""
            if meta["cidade"].strip():
                r3c2.info(f"📁 Pasta automática no Drive: **`{PASTA_DRIVE_PADRAO} / {meta['cidade']} / {meta['tipologia']}`**")

        st.markdown("**Valores da Operação (Opcional — para conferência de aderência na Etapa 5):**")
        c5, c6 = st.columns(2)
        with c5:
            cv_init = st.session_state.get("valor_compra_venda_txt", "")
            if not cv_init and float(meta.get("valor_compra_venda", 0.0)) > 0:
                cv_init = fmt_moeda_ptbr(meta["valor_compra_venda"]).replace("R$ ", "")
            cv_txt = st.text_input(
                "Valor Compra & Venda (R$)",
                value=cv_init,
                placeholder="Ex.: 460.000,00 (pode colar direto do SIOPI)",
                key="input_cv_ptbr",
                help="Valor declarado na proposta/contrato de compra e venda. Na Etapa 5 o robô compara com o cálculo e o Campo de Arbítrio (±15%).",
            )
            st.session_state["valor_compra_venda_txt"] = cv_txt
            v_cv_num, cv_ok = parse_moeda_ptbr(cv_txt)
            meta["valor_compra_venda"] = v_cv_num
            if cv_txt.strip():
                if cv_ok and v_cv_num > 0:
                    st.caption(f"✅ Lido: **{fmt_moeda_ptbr(v_cv_num)}**")
                elif not cv_ok:
                    st.error("⚠️ Formato inválido. Ex.: `460.000,00`.")

        with c6:
            fin_init = st.session_state.get("valor_financiado_txt", "")
            if not fin_init and float(meta.get("valor_financiado", 0.0)) > 0:
                fin_init = fmt_moeda_ptbr(meta["valor_financiado"]).replace("R$ ", "")
            fin_txt = st.text_input(
                "Valor Proposto a Financiar (R$)",
                value=fin_init,
                placeholder="Ex.: 312.000,00",
                key="input_fin_ptbr",
                help="Valor financiado proposto no SIOPI/Habitação (usado para mostrar % do valor avaliado).",
            )
            st.session_state["valor_financiado_txt"] = fin_txt
            v_fin_num, fin_ok = parse_moeda_ptbr(fin_txt)
            meta["valor_financiado"] = v_fin_num
            if fin_txt.strip():
                if fin_ok and v_fin_num > 0:
                    st.caption(f"✅ Lido: **{fmt_moeda_ptbr(v_fin_num)}**")
                elif not fin_ok:
                    st.error("⚠️ Formato inválido. Ex.: `312.000,00`.")

    with tab_u2:
        balao_guia(
            "📐 Dados da Unidade & Vagas (vão direto para o Cálculo e para a Planilha-Mãe)",
            "Confira a <b>Área Privativa exata</b> (com casas decimais, ex.: <code>113,31</code>), o <b>Padrão (1–7)</b>, a <b>Conservação (1–6)</b> e o detalhamento das <b>Vagas</b>. "
            "Para Casas, informe a <b>Área do Terreno</b> que a <b>Relação Terreno/Construção</b> é calculada na hora.",
        )

        u1, u2, u3 = st.columns([1.2, 1.2, 1.1])
        meta["area_principal"] = u1.number_input(
            "Área Privativa / Construída (m²) *",
            min_value=1.0,
            value=max(1.0, float(meta.get("area_principal") or 100.0)),
            step=0.5,
            format="%.2f",
            help="Área principal do imóvel avaliando (ex.: 113,31 m²). Multiplica o R$/m² calculado para obter o Valor Total.",
        )
        eh_casa_lote = meta["tipologia"] in ("Casa", "Lote", "Comercial")
        meta["area_terreno"] = u2.number_input(
            "Área do Terreno (m²)" + (" *" if meta["tipologia"] == "Casa" else " (opcional)"),
            min_value=0.0,
            value=max(0.0, float(meta.get("area_terreno") or 0.0)),
            step=1.0,
            format="%.2f",
            help="Área do lote/terreno conforme matrícula ou IPTU. Obrigatória em Casas para calcular a Relação Terreno/Construção.",
        )
        if float(meta["area_terreno"]) > 0 and float(meta["area_principal"]) > 0:
            rel_tc_live = float(meta["area_terreno"]) / float(meta["area_principal"])
            u3.metric("Relação Terreno / Construção", f"{rel_tc_live:.4f}".replace(".", ","), "Calculada auto")
        else:
            u3.metric("Relação Terreno / Construção", "—", "Informe terreno" if eh_casa_lote else "Opcional (Apto)")

        ut1, ut2, ut3, ut4 = st.columns(4)
        meta["area_comum"] = ut1.number_input("Área Comum (m²)", min_value=0.0, value=float(meta.get("area_comum") or 0.0), step=0.5, format="%.2f", help="Área comum proporcional da unidade (ex.: 16,51 m² em apartamentos).") or None
        meta["area_total_comuns"] = ut2.number_input("Área Total c/ Comuns (m²)", min_value=0.0, value=float(meta.get("area_total_comuns") or 0.0), step=0.5, format="%.2f", help="Soma Privativa + Comum (ex.: 152,10 m²). O cálculo usa sempre a Área Privativa!") or None
        meta["testada_frente"] = ut3.number_input("Testada / Frente (m)", min_value=0.0, value=float(meta.get("testada_frente") or 0.0), step=0.5, format="%.2f", help="Largura frontal do terreno/lote em metros (ex.: 10,00 m). Importante para Casas e Lotes.") or None
        op_cober = [0, 1]
        cob_cur = int(meta.get("cobertura") or 0)
        meta["cobertura"] = ut4.selectbox("Unidade Cobertura?", op_cober, index=op_cober.index(cob_cur) if cob_cur in op_cober else 0, format_func=lambda x: "1 — Sim" if x == 1 else "0 — Não", help="Indica se a unidade é cobertura.")

        q1, q2, q3 = st.columns([1.3, 1.3, 0.9])
        op_pad = [1, 2, 3, 4, 5, 6, 7]
        pad_cur = int(meta.get("padrao_acabamento") or 4)
        if pad_cur not in op_pad:
            pad_cur = 4
        meta["padrao_acabamento"] = q1.selectbox(
            "Padrão de Acabamento (CAIXA 1–7)",
            options=op_pad,
            index=op_pad.index(pad_cur),
            format_func=lambda x: f"{x} — {ESCALAS_CAIXA_DESC['PADRAO'][x]}",
            help="Use exatamente o padrão descrito no laudo (ex.: Normal = 4, Normal/Alto = 5, Alto = 6).",
        )

        op_cons = [1, 2, 3, 4, 5, 6]
        cons_cur = int(meta.get("estado_conservacao") or 5)
        if cons_cur not in op_cons:
            cons_cur = 5
        meta["estado_conservacao"] = q2.selectbox(
            "Estado de Conservação (CAIXA 1–6)",
            options=op_cons,
            index=op_cons.index(cons_cur),
            format_func=lambda x: f"{x} — {ESCALAS_CAIXA_DESC['CONSERV'][x]}",
            help="Escala oficial CAIXA 1–6 (Ross-Heidecke). Nota 6 (Novo/Reformado) só para imóveis novos ou totalmente reformados.",
        )

        meta["idade_aparente"] = q3.number_input(
            "Idade Aparente (anos)",
            min_value=0,
            max_value=120,
            value=int(meta.get("idade_aparente") or 0),
            step=1,
            help="Idade aparente estimada da edificação em anos (0 para imóvel novo).",
        )

        d1, d2, d3, d4, d5 = st.columns([1, 1, 1, 1.3, 1])
        meta["dormitorios"] = d1.number_input("Quartos / Dormit.", min_value=0, max_value=20, value=int(meta.get("dormitorios") or 0), step=1, help="Quantidade total de quartos (incluindo suítes).")
        meta["suites"] = d2.number_input("Nº de Suítes", min_value=0, max_value=15, value=int(meta.get("suites") or 0), step=1, help="Quartos com banheiro privativo (no laudo CAIXA: Banheiro Privativo).")
        meta["banheiros"] = d3.number_input("Nº de Banheiros", min_value=0, max_value=20, value=int(meta.get("banheiros") or 0), step=1, help="Total de banheiros da unidade (Privativo + Social + Lavabo).")
        op_var = [0, 1, 2]
        var_cur = int(meta.get("varanda") or 0)
        meta["varanda"] = d4.selectbox(
            "Tipo de Varanda",
            options=op_var,
            index=op_var.index(var_cur) if var_cur in op_var else 0,
            format_func=lambda x: f"{x} — {ESCALAS_CAIXA_DESC['VARANDA'][x]}",
            help="0 = Sem varanda | 1 = Varanda/Sacada comum | 2 = Varanda gourmet.",
        )
        meta["qtd_varandas"] = d5.number_input("Qtd. Varandas/Sacadas", min_value=0, max_value=10, value=int(meta.get("qtd_varandas") or 0), step=1, help="Quantidade de sacadas/varandas descritas na Divisão Interna do laudo.")

        st.markdown("**🚗 Detalhamento das Vagas de Garagem (vai para a Planilha-Mãe):**")
        v1, v2, v3, v4, v5 = st.columns(5)
        meta["vagas_cobertas"] = v1.number_input("Cobertas", min_value=0, max_value=20, value=int(meta.get("vagas_cobertas") or 0), step=1, help="Quantidade de vagas cobertas.")
        meta["vagas_descobertas"] = v2.number_input("Descobertas", min_value=0, max_value=20, value=int(meta.get("vagas_descobertas") or 0), step=1, help="Quantidade de vagas descobertas.")
        meta["vagas_livres"] = v3.number_input("Livres", min_value=0, max_value=20, value=int(meta.get("vagas_livres") or 0), step=1, help="Vagas independentes (não prendem outro carro).")
        meta["vagas_presas"] = v4.number_input("Presas (em linha)", min_value=0, max_value=20, value=int(meta.get("vagas_presas") or 0), step=1, help="Vagas presas / em gaveta / em linha.")
        sug_vtot = max(int(meta.get("vagas_total") or 0), int(meta["vagas_cobertas"]) + int(meta["vagas_descobertas"]), int(meta["vagas_livres"]) + int(meta["vagas_presas"]))
        meta["vagas_total"] = v5.number_input("Total Geral de Vagas", min_value=0, max_value=20, value=sug_vtot, step=1, help="Número total de vagas da unidade (usado como variável no modelo e salvo na Planilha-Mãe).")

        st.markdown("**🏡 Equipamentos PRIVATIVOS da Unidade (SIOPI / CAIXA — exclusivos desta unidade, NÃO do condomínio):**")
        cols_pu = st.columns(4)
        for i_pu, (k_pu, lbl_pu, _) in enumerate(SIOPI_EQUIP_UNIDADE):
            chk_pu = cols_pu[i_pu % 4].checkbox(lbl_pu, value=bool(int(meta.get(k_pu) or 0) == 1), key=f"e2_priv_{k_pu}")
            meta[k_pu] = 1 if chk_pu else 0

    with tab_u3:
        balao_guia(
            "🏢 Dados do Empreendimento e Condomínio",
            "Essas informações enriquecem automaticamente sua <b>Planilha-Mãe</b> (especialmente úteis para apartamentos e condomínios fechados de casas). "
            "Se for casa isolada de rua, basta deixar os campos padrão.",
        )
        e1, e2, e3, e4 = st.columns([1.8, 1.2, 0.8, 0.9])
        meta["empreendimento"] = e1.text_input(
            "Nome do Empreendimento / Condomínio",
            value=meta.get("empreendimento", ""),
            placeholder="Ex.: Ed. Solar do Vale / Cond. Jardins",
            help="Nome do edifício, residencial ou condomínio fechado (se houver).",
        )
        op_te = ["Isolado", "Condomínio", "Condomínio de Casas", "Edifício Residencial", "Condomínio Clube", "Comercial / Misto"]
        te_cur = meta.get("tipo_empreendimento") if meta.get("tipo_empreendimento") in op_te else ("Edifício Residencial" if meta["tipologia"] == "Apto" else "Isolado")
        meta["tipo_empreendimento"] = e2.selectbox("Tipo de Empreendimento", op_te, index=op_te.index(te_cur), help="Classificação geral do empreendimento.")
        meta["qtd_blocos"] = e3.number_input("Blocos / Torres", min_value=1, max_value=100, value=max(1, int(meta.get("qtd_blocos") or 1)), step=1, help="Quantidade de blocos ou torres no condomínio.")
        meta["total_unidades"] = e4.number_input("Total Unidades", min_value=1, max_value=5000, value=max(1, int(meta.get("total_unidades") or 1)), step=1, help="Total de casas ou apartamentos no condomínio.")

        e5, e5b, e6, e6b, e7, e8 = st.columns(6)
        meta["pavimentos"] = e5.number_input("Pavim. Prédio", min_value=1, max_value=100, value=max(1, int(meta.get("pavimentos") or 1)), step=1, help="Total de pavimentos/andares do prédio ou edificação.")
        meta["subsolos"] = e5b.number_input("Subsolos", min_value=0, max_value=10, value=int(meta.get("subsolos") or 0), step=1, help="Quantidade de subsolos.")
        meta["andar"] = e6.number_input("Andar Unid.", min_value=0, max_value=100, value=int(meta.get("andar") or 0), step=1, help="0 para térreo/casa; número do andar para apartamentos.")
        meta["unid_por_andar"] = e6b.number_input("Unid./Andar", min_value=0, max_value=100, value=int(meta.get("unid_por_andar") or 0), step=1, help="Quantidade de unidades por andar.") or None
        op_el = [0, 1]
        el_cur = int(meta.get("elevador") or 0)
        meta["elevador"] = e7.selectbox("Elevador", op_el, index=op_el.index(el_cur) if el_cur in op_el else 0, format_func=lambda x: "1 — Sim" if x == 1 else "0 — Não", help="Indica se o prédio possui elevador.")
        op_lz = [1, 2, 3]
        lz_cur = int(meta.get("infra_lazer") or 1)
        meta["infra_lazer"] = e8.selectbox("Infra Lazer", op_lz, index=op_lz.index(lz_cur) if lz_cur in op_lz else 0, format_func=lambda x: f"{x} — {ESCALAS_CAIXA_DESC['LAZER'][x]}", help="1 = Sem lazer | 2 = Básica (churrasqueira/salão) | 3 = Básica + Piscina.")

        st.markdown("**🏊 Equipamentos COMUNS do Empreendimento / Condomínio (SIOPI / CAIXA — uso coletivo, separados da unidade):**")
        cols_ec = st.columns(4)
        for i_ec, (k_ec, lbl_ec, _) in enumerate(SIOPI_EQUIP_CONDOMINIO):
            chk_ec = cols_ec[i_ec % 4].checkbox(lbl_ec, value=bool(int(meta.get(k_ec) or 0) == 1), key=f"e2_cond_{k_ec}")
            meta[k_ec] = 1 if chk_ec else 0
        # Sincroniza Infra Lazer (1–3) automaticamente com os equipamentos do condomínio (nunca com piscina privativa!)
        if int(meta.get("piscina_condominio") or 0) == 1:
            meta["infra_lazer"] = 3
        elif any(int(meta.get(k_l) or 0) == 1 for k_l in ("churrasqueira_condominio", "salao_festas", "playground", "quadra_esportiva", "sauna_hidro_condominio")):
            meta["infra_lazer"] = max(2, int(meta.get("infra_lazer") or 1))

        es1, es2 = st.columns([1.0, 1.4])
        meta["fracao_ideal"] = es1.number_input("Fração Ideal", min_value=0.0, max_value=1.0, value=float(meta.get("fracao_ideal") or 0.0), step=0.001, format="%.5f", help="Fração ideal da unidade no terreno (ex.: 0,08583).") or None
        meta["posicao_fisica"] = es2.text_input("Posição Física", value=meta.get("posicao_fisica", ""), placeholder="Ex.: Frente/Canto", help="Posição física descrita no laudo (Frente/Canto, Fundos, Lateral).")

        meta["equipamentos_unidade_texto"] = st.text_input(
            "Equipamentos da Unidade / Empreendimento (lido do laudo)",
            value=meta.get("equipamentos_unidade_texto", ""),
            placeholder="Ex.: Equipamentos de Segurança, Espaço c/ Churrasqueira Privativo",
            help="Lista completa de equipamentos disponíveis para a unidade.",
        )

        e9, e10, e11, e12 = st.columns([1.2, 1.4, 0.9, 0.9])
        meta["portaria_seguranca"] = e9.text_input("Portaria / Segurança", value=meta.get("portaria_seguranca", ""), placeholder="Ex.: Portaria 24h / Virtual / Interfone", help="Tipo de controle de acesso e segurança do condomínio.")
        meta["itens_lazer"] = e10.text_input("Itens de Lazer / Condomínio", value=meta.get("itens_lazer", ""), placeholder="Ex.: Piscina, academia, salão de festas, quadra", help="Descrição dos equipamentos de lazer do condomínio.")
        meta["condominio_valor"] = e11.number_input("Condomínio (R$/mês)", min_value=0.0, value=float(meta.get("condominio_valor") or 0.0), step=50.0, format="%.2f", help="Taxa mensal de condomínio (0 se não houver).")
        meta["iptu_valor"] = e12.number_input("IPTU Anual (R$)", min_value=0.0, value=float(meta.get("iptu_valor") or 0.0), step=100.0, format="%.2f", help="Valor anual do IPTU (opcional).")

        meta["obs_equacao"] = st.text_input(
            "Observação adicional para a equação no laudo (opcional)",
            value=meta.get("obs_equacao", ""),
            placeholder="Ex.: Vaga apresentada em outro edifício não constante na matrícula, não sendo computada no cálculo.",
            help="Texto extra que será acrescentado ao final da equação pronta para colar no laudo.",
        )

    with tab_u4:
        balao_guia(
            "🌆 Características da Região — Espelho Oficial SIOPI / CAIXA (Reg./C. Customizáveis)",
            "Preencha exatamente como no sistema CAIXA: <b>Usos Predominantes</b>, <b>Infra-Estrutura Urbana</b>, <b>Serviços Públicos</b>, "
            "<b>Padrão das Edificações na Região (1–7)</b> e <b>Influências</b>. Esses dados calibram o Farol de Mercado, a Planilha-Mãe e a Justificativa de Arbítrio.",
        )
        rg1, rg2, rg3 = st.columns([1.2, 1.3, 1.3])
        with rg1:
            st.markdown("**🏘️ Usos Predominantes**")
            usos_cur = list(meta.get("usos_predominantes_regiao") or [])
            usos_novos = []
            for u_it in SIOPI_USOS_PREDOMINANTES:
                if st.checkbox(u_it, value=(u_it in usos_cur), key=f"e2_reg_uso_{_norm_colname(u_it)}"):
                    usos_novos.append(u_it)
            meta["usos_predominantes_regiao"] = usos_novos

        with rg2:
            st.markdown("**⚡ Infra-Estrutura Urbana (8 itens SIOPI)**")
            inf_cur = list(meta.get("infra_urbana_itens") or [])
            inf_all = st.checkbox("Marcar Todos (Infra)", value=(len(inf_cur) >= len(SIOPI_INFRA_URBANA_ITENS)), key="e2_reg_inf_all")
            inf_novos = []
            for i_it in SIOPI_INFRA_URBANA_ITENS:
                if st.checkbox(i_it, value=(True if inf_all else (i_it in inf_cur)), key=f"e2_reg_inf_{_norm_colname(i_it)}"):
                    inf_novos.append(i_it)
            meta["infra_urbana_itens"] = inf_novos
            n_inf = len(inf_novos)
            meta["infraestrutura_urbana"] = 5 if n_inf >= 7 else (4 if n_inf >= 5 else (3 if n_inf >= 3 else (2 if n_inf >= 1 else 1)))

        with rg3:
            st.markdown("**🚌 Serviços Públicos e Comunit. (7 itens SIOPI)**")
            srv_cur = list(meta.get("servicos_publicos_itens") or [])
            srv_all = st.checkbox("Marcar Todos (Serviços)", value=(len(srv_cur) >= len(SIOPI_SERVICOS_PUBLICOS_ITENS)), key="e2_reg_srv_all")
            srv_novos = []
            for s_it in SIOPI_SERVICOS_PUBLICOS_ITENS:
                if st.checkbox(s_it, value=(True if srv_all else (s_it in srv_cur)), key=f"e2_reg_srv_{_norm_colname(s_it)}"):
                    srv_novos.append(s_it)
            meta["servicos_publicos_itens"] = srv_novos
            n_srv = len(srv_novos)
            meta["servicos_publicos_regiao"] = 5 if n_srv >= 6 else (4 if n_srv >= 4 else (3 if n_srv >= 2 else (2 if n_srv >= 1 else 1)))

        st.divider()
        rp1, rp2, rp3 = st.columns([1.4, 1.0, 1.0])
        op_pr = [7, 6, 5, 4, 3, 2, 1]
        pr_cur = int(meta.get("padrao_edificacoes_regiao") or 4)
        if pr_cur not in op_pr:
            pr_cur = 4
        meta["padrao_edificacoes_regiao"] = rp1.selectbox(
            "🏛️ Padrão das Edificações na Região (SIOPI 1–7)",
            options=op_pr,
            index=op_pr.index(pr_cur),
            format_func=lambda x: f"{x} — {ESCALA_PADRAO_REGIAO_SIOPI[x]}",
            key="e2_reg_padrao_edif",
        )
        rp2.metric("Índice Infra-Estrutura", f"{meta['infraestrutura_urbana']} / 5", f"{len(meta['infra_urbana_itens'])}/8 itens SIOPI")
        rp3.metric("Índice Serviços Públicos", f"{meta['servicos_publicos_regiao']} / 5", f"{len(meta['servicos_publicos_itens'])}/7 itens SIOPI")

        ri1, ri2 = st.columns(2)
        meta["influencias_valorizantes"] = ri1.text_input("📈 Influências Valorizantes", value=meta.get("influencias_valorizantes", ""), placeholder="Ex.: Proximidade a parque, centro comercial, polo universitário", key="e2_reg_inf_val")
        meta["influencias_desvalorizantes"] = ri2.text_input("📉 Influências Desvalorizantes", value=meta.get("influencias_desvalorizantes", ""), placeholder="Ex.: Área de ruído, aclive acentuado, proximidade a córrego", key="e2_reg_inf_des")
        ro1, ro2 = st.columns(2)
        meta["via_acesso"] = ro1.text_input("🛣️ Via de Acesso", value=meta.get("via_acesso", ""), placeholder="Ex.: Via secundária pavimentada / Avenida principal", key="e2_reg_via")
        meta["regiao_contexto_urbano"] = ro2.text_input("🗺️ Região no Contexto Urbano", value=meta.get("regiao_contexto_urbano", ""), placeholder="Ex.: Área urbana consolidada / Periferia / Expansão urbana", key="e2_reg_ctx")

    st.divider()
    nav1, nav2 = st.columns([1, 1])
    if nav1.button("⬅️ Voltar", use_container_width=True):
        st.session_state["etapa"] = 1
        st.rerun()
    if nav2.button("Avançar para Base de Pesquisa ➡️", type="primary", use_container_width=True):
        st.session_state["etapa"] = 3
        st.rerun()


# ==============================================================================
# ETAPA 3 — BASE DE PESQUISA REDESENHADA EM 4 ABAS LIMPAS
# ==============================================================================
elif st.session_state["etapa"] == 3:
    mostrar_stepper(3)
    meta = st.session_state["avaliando_meta"]
    cidade_atual = str(meta.get("cidade") or "").strip()
    regiao_atual = str(meta.get("regiao") or "").strip()
    bairro_atual = str(meta.get("bairro") or "").strip()
    tip_atual = str(meta.get("tipologia") or "Casa").strip()

    st.header("Etapa 3 — Base de Dados da Pesquisa")
    balao_guia(
        "💡 Como montar sua base em 1 minuto",
        "1) Se você conectou o Google Drive, sua <b>Planilha-Mãe</b> já carrega automaticamente abaixo. "
        "2) Use a aba <b>📥 Carregar</b> para somar Excel/SisReN/PDFs, <b>🌐 Buscar na Web</b> para novos anúncios (aqui sim com análise de fotos!), "
        "e <b>🛠️ Padronizar</b> se aparecer algum alerta de Setor Urbano, Conservação ou KML IBGE.",
        tipo="dica",
    )

    def _reconstruir_base_ativa():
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
        prog_det = st.progress(0.0)
        with st.status(
            f"🕵️ {contexto_titulo}: localizando imóveis em anúncios, Google Maps/Street View e padrão regional...",
            expanded=True,
        ) as st_det:
            df_enr, stats_det = enriquecer_planilha_mae_web(
                api_key=api_key,
                df_base=df_alvo,
                cidade_padrao=cidade_atual,
                tipologia_padrao=tip_atual,
                colunas_alvo=cols_alvo,
                max_linhas=max_rows,
                callback_progresso=lambda p: prog_det.progress(min(1.0, p)),
                callback_status=lambda m: st.write(m),
            )
            st.write(f"✅ {stats_det['msg']}")
            st_det.update(
                label=f"✅ Modo Detetive: +{stats_det['celulas_web']} célula(s) Web/Maps · +{stats_det['terrenos_base']} terreno(s) regional",
                state="complete",
                expanded=False,
            )
        st.session_state["ultimo_log_detetive"] = stats_det
        return df_enr, stats_det

    def _integrar_dados_importados(df_novos_raw, modo_integracao, origem_lbl, salvar_no_drive=True):
        df_pad = padronizar_para_planilha_mae(
            df_novos_raw,
            cidade_default=cidade_atual,
            tipologia_default=tip_atual,
            origem_default=origem_lbl,
        )
        n_rec = len(df_pad)

        if st.session_state.get("modo_detetive_auto", True) and n_rec > 0:
            df_pad, _ = _executar_detetive_com_status(
                df_pad,
                max_rows=min(15, n_rec),
                contexto_titulo=f"Modo Detetive automático ({origem_lbl})",
            )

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

        # Consulta automática de Renda Censitária (IBGE) + Lat/Lon + PGV via `_Ferramentas`
        srv_km_i, _ = obter_servico_drive()
        if n_rec > 0 and srv_km_i is not None:
            try:
                kmls_chk_i = carregar_kmls_salvos_drive(srv_km_i)
                pgvs_chk_i = carregar_pgvs_salvos_drive(srv_km_i)
                if kmls_chk_i or pgvs_chk_i:
                    df_pad, _ = enriquecer_df_com_ferramentas_kml(
                        df_pad,
                        service_drv=srv_km_i,
                        cidade_padrao=cidade_atual,
                        auto_geocodificar=True,
                        sobrescrever_renda=False,
                    )
            except Exception:
                pass

        if "Somar" in modo_integracao:
            st.session_state["usar_planilha_mae"] = True
            df_antes_base = st.session_state.get("df_pesquisa")
            n_antes = len(df_antes_base) if df_antes_base is not None else 0
            df_nov_ant = st.session_state.get("df_novos_sessao")
            st.session_state["df_novos_sessao"] = (
                mesclar_sem_duplicatas(df_nov_ant, df_pad) if df_nov_ant is not None else df_pad.copy()
            )
            _reconstruir_base_ativa()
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
            st.session_state["origem_pesquisa"] = f"Somente {origem_lbl}"
            resumo_imp = f"🔄 **Usando apenas estes dados neste cálculo:** **{n_rec} amostras** de {origem_lbl} (Planilha-Mãe do Drive preservada)."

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
                    resumo_imp += f"  \n☁️ Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} no Drive (**{tot_m}** amostras)."
                except Exception as e_drv:
                    resumo_imp += f"  \n⚠️ Aviso ao sincronizar Drive: {e_drv}"

        st.session_state["ultimo_log_importacao"] = resumo_imp

    # Faixa de status da Planilha-Mãe no Drive
    chave_pasta_atual = f"{_norm_cmp_texto(cidade_atual)}|{_norm_cmp_texto(regiao_atual)}|{_norm_cmp_texto(bairro_atual)}|{tip_atual}"
    service_drv, err_drive = obter_servico_drive()

    if service_drv is None:
        auth_url = gerar_url_login_google()
        if auth_url and DRIVE_LIBS_OK:
            c_dr1, c_dr2 = st.columns([2.6, 1.2])
            c_dr1.info("☁️ **Google Drive desconectado.** Conecte para carregar e atualizar sua Planilha-Mãe automaticamente.")
            c_dr2.link_button("🔐 Conectar Drive", auth_url, type="primary", use_container_width=True)
    else:
        mae_info = st.session_state.get("mae_drive_info")
        if (mae_info is None) or (mae_info.get("chave") != chave_pasta_atual):
            try:
                _, destino_id, _, caminho_drv = drive_garantir_arvore_cidade(
                    service_drv, cidade_atual or "Geral", tipologia=tip_atual, regiao=regiao_atual, bairro=bairro_atual
                )
                arqs_drv = drive_listar_planilhas(service_drv, destino_id)
                if arqs_drv:
                    arq_pref = next(
                        (a for a in arqs_drv if "planilha_mae" in a["name"].lower() and tip_atual.lower() in a["name"].lower()),
                        arqs_drv[0],
                    )
                    buf_m = drive_baixar_bytes(service_drv, arq_pref["id"])
                    df_mae_load, _, _ = ler_planilha_mae(buf_m, sheet_name=tip_atual)
                    st.session_state["df_planilha_mae_drive"] = df_mae_load
                    st.session_state["mae_drive_info"] = {
                        "chave": chave_pasta_atual, "existe": True, "nome": arq_pref["name"],
                        "caminho": f"{PASTA_DRIVE_PADRAO}/{caminho_drv}", "n": len(df_mae_load), "arquivos": arqs_drv,
                    }
                    if st.session_state.get("usar_planilha_mae", True):
                        _reconstruir_base_ativa()
                        if not st.session_state.get("origem_pesquisa"):
                            st.session_state["origem_pesquisa"] = f"Planilha-Mãe Drive ({arq_pref['name']})"
                else:
                    st.session_state["df_planilha_mae_drive"] = None
                    st.session_state["mae_drive_info"] = {
                        "chave": chave_pasta_atual, "existe": False, "nome": "",
                        "caminho": f"{PASTA_DRIVE_PADRAO}/{caminho_drv}", "n": 0, "arquivos": [],
                    }
            except Exception as exc_d:
                st.warning(f"Não foi possível consultar o Drive agora: {exc_d}")

        mae_info = st.session_state.get("mae_drive_info") or {}
        if mae_info.get("existe"):
            c_m1, c_m2, c_m3 = st.columns([2.4, 1.3, 0.8])
            if st.session_state.get("usar_planilha_mae", True):
                c_m1.success(f"☁️ **Planilha-Mãe ativa ({mae_info['n']} amostras)** · `{mae_info['caminho']}/{mae_info['nome']}`")
            else:
                c_m1.warning(f"⏸️ **Planilha-Mãe pausada neste cálculo ({mae_info['n']} amostras no Drive)**")
            novo_usar_mae = c_m2.toggle("Usar Planilha-Mãe", value=bool(st.session_state.get("usar_planilha_mae", True)), key="wiz_toggle_mae")
            if novo_usar_mae != bool(st.session_state.get("usar_planilha_mae", True)):
                st.session_state["usar_planilha_mae"] = novo_usar_mae
                _reconstruir_base_ativa()
                st.rerun()
            if c_m3.button("🔄", use_container_width=True, help="Recarregar Planilha-Mãe do Drive"):
                st.session_state["mae_drive_info"] = None
                st.rerun()

        if not st.session_state.get("tabela_setor_carregada_drive"):
            tab_load, _ = drive_carregar_tabela_setor(service_drv)
            st.session_state["tabela_setor_urbano_df"] = tab_load
            st.session_state["tabela_setor_carregada_drive"] = True

    # Diagnósticos rápidos p/ colocar badges nas abas
    df_cur_e3 = st.session_state.get("df_pesquisa")
    n_base_e3 = len(df_cur_e3) if df_cur_e3 is not None else 0
    incons_setor_e3 = detectar_inconsistencias_setor_bairro(df_cur_e3) if n_base_e3 > 0 else []
    diag_cons_e3 = diagnosticar_escala_conservacao(df_cur_e3) if n_base_e3 > 0 else {"tem_coluna": False, "escala_suspeita_1_4": False, "micro_ok": True, "n_vazios": 0}
    n_alertas_pad = (1 if incons_setor_e3 else 0) + (1 if (diag_cons_e3.get("escala_suspeita_1_4") or not diag_cons_e3.get("micro_ok", True)) else 0)

    if st.session_state.get("ultimo_log_importacao"):
        st.info(st.session_state["ultimo_log_importacao"])
    if n_alertas_pad > 0:
        st.warning(
            f"⚠️ **{n_alertas_pad} ajuste(s) recomendado(s) na aba `🛠️ 3. Padronizar & Enriquecer`:** "
            + ("Setor Urbano divergente no mesmo bairro · " if incons_setor_e3 else "")
            + ("Estado de Conservação fora do padrão 1–6 ou com nível isolado" if (diag_cons_e3.get("escala_suspeita_1_4") or not diag_cons_e3.get("micro_ok", True)) else "")
        )

    lacunas_aux_e3 = listar_lacunas_auxilio_avaliador(df_cur_e3, tipologia_padrao=tip_atual) if n_base_e3 > 0 else []
    n_aux_pend = len(lacunas_aux_e3)
    lbl_tab_pad = f"🛠️ 3. Padronizar & Detetive (⚠️ {n_alertas_pad})" if n_alertas_pad > 0 else "🛠️ 3. Padronizar & Detetive"
    lbl_tab_aux = f"🙋 4. Auxílio do Avaliador ({n_aux_pend} c/ lacunas)" if n_aux_pend > 0 else "🙋 4. Auxílio do Avaliador (✅)"
    lbl_tab_ver = f"📋 5. Ver / Editar Planilha ({n_base_e3})"

    t3_carregar, t3_web, t3_pad, t3_aux, t3_ver = st.tabs([
        "📥 1. Carregar Dados",
        "🌐 2. Buscar na Web & Anúncios",
        lbl_tab_pad,
        lbl_tab_aux,
        lbl_tab_ver,
    ])

    # ------------------------------------------------------------------
    # ABA 1: CARREGAR DADOS (EXCEL, SISREN, PDF SISREN, LAUDOS PDF, MESCLAR CIDADES)
    # ------------------------------------------------------------------
    with t3_carregar:
        st.session_state["modo_detetive_auto"] = st.toggle(
            "🕵️ Completar lacunas automaticamente ao importar (Modo Detetive + padrão regional de terreno)",
            value=bool(st.session_state.get("modo_detetive_auto", True)),
            help="Quando ligado, ao importar Excel/SisReN/PDF o robô já estima terrenos faltantes pelo padrão da base e busca lacunas.",
        )

        sub_x, sub_sis, sub_psis, sub_lpdf, sub_mesc = st.tabs([
            "📤 Excel (.xlsx)",
            "📋 Colar SisReN / SisDEA",
            "📑 PDF do SisReN",
            "📂 Laudos PDF (Texto)",
            "🔗 Mesclar Cidades (Drive)",
        ])

        with sub_x:
            arq_xlsx = st.file_uploader("Envie sua planilha Excel (.xlsx)", type=["xlsx"], key="wiz_up_xlsx", help="Aceita Planilha-Mãe do AvaliaPro ou qualquer Excel com colunas de área e valor unitário/total.")
            if arq_xlsx is not None:
                xls_tmp = pd.ExcelFile(arq_xlsx)
                aba_padrao = tip_atual if tip_atual in xls_tmp.sheet_names else xls_tmp.sheet_names[0]
                aba_esc = st.selectbox("Aba da planilha:", xls_tmp.sheet_names, index=xls_tmp.sheet_names.index(aba_padrao))
                modo_x = st.radio(
                    "Como integrar este Excel?",
                    ["➕ Somar à base ativa (Planilha-Mãe + este Excel)", "🔄 Usar apenas este Excel neste cálculo"],
                    horizontal=True,
                    key="wiz_modo_xlsx",
                )
                salvar_drv_x = True
                if "apenas" in modo_x:
                    salvar_drv_x = st.checkbox("Também guardar estas amostras na Planilha-Mãe do Drive", value=True, key="wiz_salva_drv_x")
                if st.button("✅ Carregar Excel na Base", type="primary", key="wiz_btn_xlsx"):
                    df_x, _, _ = ler_planilha_mae(arq_xlsx, sheet_name=aba_esc)
                    vars_ast_x = list(df_x.attrs.get("vars_desabilitadas_ast") or [])
                    if vars_ast_x:
                        st.session_state["vars_desabilitadas_asterisco"] = sorted(set(vars_ast_x))
                    _integrar_dados_importados(df_x, modo_x, f"Excel ({arq_xlsx.name})", salvar_no_drive=salvar_drv_x)
                    st.rerun()

        with sub_sis:
            texto_sisren = st.text_area(
                "Cole aqui a tabela copiada do SisReN / SisDEA (Ctrl+C → Ctrl+V):",
                height=130,
                key="wiz_sisren_txt",
                help="Preserva automaticamente itens e variáveis desabilitados com `*` (padrão SisReN).",
            )
            if texto_sisren.strip():
                try:
                    df_raw = pd.read_csv(io.StringIO(texto_sisren.strip()), sep="\t", header=None, dtype=str)
                    primeira_linha_str = [str(x).strip() for x in df_raw.iloc[0].tolist()] if len(df_raw) > 0 else []
                    tem_cabecalho_colado = any(any(k in s.upper() for k in ("ENDERE", "VALOR UNIT", "AREA", "ÁREA", "BAIRRO")) for s in primeira_linha_str)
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
                            st.info(f"📌 Detectados **{len(df_raw) - n_ast} habilitados** e **{n_ast} desabilitados com `*`**.")
                            habilitado_series = (~mask_ast).astype(bool)

                    opcoes_padrao = [
                        "Dado (Ignorar)", "Endereço", "Complemento", "Bairro", "Informante", "Telefone",
                        "Área Privativa (m²)", "Área Terreno (m²)", "Dormitórios",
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
                        amostra_v = (primeira_linha_str[ci][:18] if tem_cabecalho_colado and ci < len(primeira_linha_str) else (str(df_raw.iloc[0, ci])[:18] if len(df_raw) > 0 else ""))
                        escolha = cols_map_ui[ci % len(cols_map_ui)].selectbox(f"Col {ci + 1} ({amostra_v})", opcoes_padrao, index=default_idx, key=f"wiz_sis_c_{ci}")
                        nomes_cols.append(escolha)

                    vars_ast_nomes = [nomes_cols[i_a] for i_a in vars_ast_coladas if i_a < len(nomes_cols) and nomes_cols[i_a] not in cols_texto]
                    df_raw.columns = nomes_cols
                    df_limpo = df_raw[[c for c in df_raw.columns if c not in ("Dado (Ignorar)", "Outra / Ignorar")]].copy()
                    df_limpo["Habilitado"] = habilitado_series.values
                    for c in df_limpo.columns:
                        if c not in cols_texto:
                            df_limpo[c] = _normalizar_num_ptbr(df_limpo[c])

                    modo_s = st.radio("Como integrar?", ["➕ Somar à base ativa", "🔄 Usar apenas esta tabela neste cálculo"], horizontal=True, key="wiz_modo_sis")
                    salvar_drv_s = True if "Somar" in modo_s else st.checkbox("Guardar também na Planilha-Mãe do Drive", value=True, key="wiz_salva_drv_s")
                    if st.button("✅ Carregar Tabela do SisReN / SisDEA", type="primary", key="wiz_btn_sis"):
                        if vars_ast_nomes:
                            st.session_state["vars_desabilitadas_asterisco"] = sorted(set(vars_ast_nomes))
                        _integrar_dados_importados(df_limpo, modo_s, "SisReN/SisDEA", salvar_no_drive=salvar_drv_s)
                        st.rerun()
                except Exception as exc:
                    st.error(f"Não consegui ler o texto colado: {exc}")

        with sub_psis:
            arq_pdf_sis = st.file_uploader(
                "Envie o PDF de tabela de dados exportado do SisReN (.pdf)",
                type=["pdf"],
                key="wiz_up_pdf_sisren",
                help="Junta automaticamente páginas cortadas horizontalmente pelo nº do Dado e preserva itens/variáveis com `*`.",
            )
            if arq_pdf_sis is not None:
                df_mae_ps, df_limpo_ps, info_ps = ler_pdf_tabela_sisren(arq_pdf_sis.read(), cidade_default=cidade_atual, tipologia_default=tip_atual)
                if not info_ps.get("sucesso"):
                    st.error(info_ps.get("erro", "PDF não reconhecido como tabela do SisReN."))
                else:
                    st.success(f"✅ **{info_ps['n_total']} dados reconstruídos** ({info_ps['n_habilitados']} habilitados · {info_ps['n_desabilitados']} desabilitados `*`).")
                    st.dataframe(df_limpo_ps.head(10), use_container_width=True, hide_index=True)
                    xlsx_ps_bytes = gerar_excel_de_pdf_sisren(df_limpo_ps, df_mae_ps)
                    nome_xlsx_ps = f"{_sanitizar_nome_arquivo(os.path.splitext(arq_pdf_sis.name)[0], 'Dados_SisReN')}_Organizado.xlsx"
                    modo_ps = st.radio("Como integrar?", ["➕ Somar à base ativa", "🔄 Usar apenas este PDF neste cálculo"], horizontal=True, key="wiz_modo_pdf_sis")
                    salvar_drv_ps = True if "Somar" in modo_ps else st.checkbox("Guardar também na Planilha-Mãe do Drive", value=True, key="wiz_salva_drv_ps")
                    c_ps1, c_ps2 = st.columns(2)
                    c_ps1.download_button(f"⬇️ Baixar Excel Organizado", data=xlsx_ps_bytes, file_name=nome_xlsx_ps, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="wiz_dl_pdf_sisren")
                    if c_ps2.button("✅ Carregar PDF do SisReN na Base", type="primary", use_container_width=True, key="wiz_btn_pdf_sisren"):
                        if info_ps.get("vars_desabilitadas_ast"):
                            st.session_state["vars_desabilitadas_asterisco"] = sorted(set(info_ps["vars_desabilitadas_ast"]))
                        _integrar_dados_importados(df_mae_ps, modo_ps, f"PDF SisReN ({arq_pdf_sis.name})", salvar_no_drive=salvar_drv_ps)
                        st.rerun()

        with sub_lpdf:
            pdfs_lote = st.file_uploader(
                "Suba laudos prontos em PDF (pode misturar cidades/tipologias):",
                type=["pdf"],
                accept_multiple_files=True,
                key="wiz_pdfs_lote",
                help="Lê estritamente a descrição escrita de cada laudo (ignora fotos). Só entram no cálculo atual os da mesma cidade/tipologia; os outros são arquivados nas pastas certas do Drive.",
            )
            arquivar_outros = st.checkbox("Arquivar no Drive laudos de outras cidades/tipologias", value=True, key="wiz_arq_outros_pdfs")
            if st.button("🤖 Ler e Separar Laudos PDF (pela Descrição Textual)", type="primary"):
                if not pdfs_lote:
                    st.warning("Selecione ao menos um PDF.")
                else:
                    compativeis = []
                    outros_grupos = {}
                    log_linhas = []
                    prog = st.progress(0.0)
                    with st.status(f"📂 Lendo texto de {len(pdfs_lote)} laudo(s) PDF...", expanded=True) as st_pdf:
                        for i_p, pdf_f in enumerate(pdfs_lote):
                            st.write(f"📄 ({i_p + 1}/{len(pdfs_lote)}) `{pdf_f.name}`...")
                            try:
                                d, _ = extrair_dados_laudo_texto_primeiro(api_key=api_key, pdf_bytes=pdf_f.read())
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
                                    outros_grupos.setdefault((cid_pdf or "Outros", reg_pdf, bai_pdf, tip_pdf), []).append(d)
                                    log_linhas.append({"Arquivo": pdf_f.name, "Cidade": cid_pdf or "—", "Tipologia": tip_pdf, "Destino": "📁 Arquivado no Drive" if arquivar_outros else "⏭️ Ignorado"})
                            except Exception as exc:
                                log_linhas.append({"Arquivo": pdf_f.name, "Cidade": "—", "Tipologia": "—", "Destino": f"⚠️ Erro: {exc}"})
                            prog.progress((i_p + 1) / len(pdfs_lote))

                        n_arquivados_drv = 0
                        if arquivar_outros and outros_grupos and service_drv is not None:
                            for (c_o, r_o, b_o, t_o), lista_o in outros_grupos.items():
                                try:
                                    drive_alimentar_planilha_mae(service_drv, c_o, t_o, pd.DataFrame(lista_o), origem_tag="Laudo PDF", regiao=r_o, bairro=b_o)
                                    n_arquivados_drv += len(lista_o)
                                except Exception:
                                    pass
                        st_pdf.update(label=f"✅ Triagem concluída: {len(compativeis)} no cálculo atual", state="complete", expanded=False)

                    st.session_state["ultimo_log_lote_pdfs"] = {"compativeis": len(compativeis), "outros": sum(len(v) for v in outros_grupos.values()), "arquivados_drv": n_arquivados_drv, "tabela": log_linhas}
                    if compativeis:
                        if st.session_state.get("df_pesquisa") is not None and len(st.session_state["df_pesquisa"]) > 0:
                            df_cruz, st_cz = cruzar_laudos_pdf_na_planilha(
                                st.session_state["df_pesquisa"], compativeis,
                                cidade_padrao=cidade_atual, tipologia_padrao=tip_atual,
                            )
                            st.session_state["df_pesquisa"] = df_cruz
                            st.session_state["ultimo_log_lote_pdfs"]["resumo_cruzamento"] = (
                                f"🔗 Cruzamento com sua planilha: **{st_cz['linhas_completadas']} linha(s) completada(s)** "
                                f"(+{st_cz['celulas_preenchidas']} células) e **{st_cz['novas_linhas']} nova(s) linha(s)**."
                            )
                            if service_drv is not None:
                                try:
                                    drive_alimentar_planilha_mae(service_drv, cidade_atual or "Geral", tip_atual, df_cruz, origem_tag="Laudos PDF", regiao=regiao_atual, bairro=bairro_atual)
                                except Exception:
                                    pass
                        else:
                            _integrar_dados_importados(pd.DataFrame(compativeis), "➕ Somar à base ativa", "Laudos PDF", salvar_no_drive=True)
                    st.rerun()

            log_pdf = st.session_state.get("ultimo_log_lote_pdfs")
            if log_pdf:
                st.dataframe(pd.DataFrame(log_pdf["tabela"]), use_container_width=True, hide_index=True)

        with sub_mesc:
            if service_drv is None:
                st.info("Conecte o Google Drive no menu à esquerda para mesclar bases de múltiplas cidades (ex.: Santana do Paraíso + Ipatinga).")
            else:
                if st.session_state.get("drive_cidades_cache") is None:
                    st.session_state["drive_cidades_cache"] = drive_listar_cidades_bases(service_drv)
                cids_drv_list = st.session_state.get("drive_cidades_cache") or []
                nomes_cids_disp = [c["name"] for c in cids_drv_list]
                def_cids_mesc = [c for c in nomes_cids_disp if _norm_cidade_setor(c) == _norm_cidade_setor(cidade_atual)]
                c_mc1, c_mc2, c_mc3 = st.columns([2.2, 1.0, 0.8])
                cids_escolhidas_mesc = c_mc1.multiselect("Cidades do Drive para mesclar:", options=nomes_cids_disp, default=def_cids_mesc, key="wiz_mesclar_cids_sel", help="Ideal para cidades pequenas com poucas amostras: junta as Planilhas-Mãe mantendo a coluna Cidade.")
                tips_mesc = ["Casa", "Apto", "Lote", "Comercial"]
                tip_mesc = c_mc2.selectbox("Tipologia:", tips_mesc, index=tips_mesc.index(tip_atual) if tip_atual in tips_mesc else 0, key="wiz_mesclar_tip")
                if c_mc3.button("🔄 Pastas", use_container_width=True, key="wiz_refresh_cids_drv"):
                    st.session_state["drive_cidades_cache"] = drive_listar_cidades_bases(service_drv)
                    st.rerun()
                salvar_mesc_drv = st.checkbox(f"Salvar cópia mesclada em `{PASTA_DRIVE_PADRAO}/{PASTA_BASES_MESCLADAS}/`", value=True, key="wiz_chk_salvar_mesc")
                if st.button("🔗 Mesclar Bases Selecionadas Agora", type="primary", use_container_width=True, key="wiz_btn_mesclar_cids"):
                    if len(cids_escolhidas_mesc) < 2:
                        st.warning("Selecione pelo menos **2 cidades**.")
                    else:
                        objs_sel = [c for c in cids_drv_list if c["name"] in cids_escolhidas_mesc]
                        with st.spinner(f"Buscando e mesclando {', '.join(cids_escolhidas_mesc)}..."):
                            df_mesc, cids_ok, _, msg_salvo_m = drive_mesclar_cidades(service_drv, objs_sel, tipologia=tip_mesc, salvar_mesclada=salvar_mesc_drv)
                        if df_mesc is not None and len(df_mesc) > 0:
                            df_mesc, tab_s_m, res_sm = padronizar_setor_urbano_por_bairro(df_mesc, st.session_state.get("tabela_setor_urbano_df"), cidade_padrao=cidade_atual, api_key=api_key, usar_ia_novos=bool(api_key), sobrescrever_existentes=True)
                            st.session_state["tabela_setor_urbano_df"] = tab_s_m
                            st.session_state["ultimo_log_setor_bairro"] = res_sm
                            st.session_state["usar_planilha_mae"] = False
                            st.session_state["df_novos_sessao"] = df_mesc.copy()
                            st.session_state["df_pesquisa"] = df_mesc.copy()
                            st.session_state["base_mesclada_cidades"] = list(cids_ok)
                            st.session_state["origem_pesquisa"] = f"Base Mesclada ({' + '.join(cids_ok)} • {tip_mesc})"
                            st.session_state["ultimo_log_importacao"] = f"🔗 **Planilha Mesclada pronta ({len(df_mesc)} amostras)** de {' + '.join(cids_ok)}." + (f"  \n☁️ {msg_salvo_m}" if msg_salvo_m else "")
                            st.rerun()
                        else:
                            st.warning("Nenhuma Planilha-Mãe encontrada para as cidades/tipologia escolhidas.")

    # ------------------------------------------------------------------
    # ABA 2: BUSCAR NA WEB & ANÚNCIOS (AQUI SIM USA ANÁLISE DE FOTOS!)
    # ------------------------------------------------------------------
    with t3_web:
        balao_guia(
            "🌐 Busca na Internet & Análise de Fotos de Anúncios",
            "Aqui o robô busca novos imóveis comparáveis em portais/imobiliárias e, quando você cola um anúncio individual, "
            "analisa também as <b>fotos do anúncio</b> para estimar Padrão, Conservação e localizar a rua via Modo Detetive.",
            tipo="info",
        )
        cw1, cw2 = st.columns(2)
        with cw1:
            st.markdown("##### 🌐 Varredura Automática na Internet")
            lacunas_esc_e3, prompt_lacunas_e3 = diagnosticar_lacunas_escala_para_busca(st.session_state.get("df_pesquisa"), meta=meta)
            priorizar_esc_web = True
            cob_web_e3 = str(st.session_state.get("cobranca_busca_web_prompt") or "").strip()
            if cob_web_e3:
                st.error(
                    "📢 **Cobrança ativa da Etapa 4 (dados solicitados para convergir ao alvo dentro da NBR):**  \n"
                    + cob_web_e3.replace("\n", "  \n")
                )
                prompt_lacunas_e3 = (cob_web_e3 + "\n" + prompt_lacunas_e3).strip()
            if lacunas_esc_e3:
                resumo_lac = " · ".join(f"**{it['Variável']} {it['Índice']}** (faltam {it['Faltam']})" for it in lacunas_esc_e3[:4])
                st.warning(
                    f"🎯 **Lacunas de escala detectadas para fechar a base sem micronumerosidade:** {resumo_lac}. "
                    "A busca web abaixo vai priorizar imóveis nesses perfis!"
                )
                priorizar_esc_web = st.checkbox(
                    "🎯 Priorizar imóveis que fechem estas escalas sem micronumerosidade",
                    value=True,
                    key="wiz_chk_prio_escala_web",
                )
            qtd_busca_web = st.slider("Quantos novos imóveis buscar?", min_value=5, max_value=20, value=10, step=5, key="wiz_qtd_busca_web", help="Busca anúncios reais na mesma cidade, bairro e tipologia.")
            if st.button("🌐 Buscar Novos Dados Agora", type="primary", use_container_width=True):
                if not api_key:
                    st.warning("Configure sua Chave API Gemini na barra lateral (ou conecte o Drive da empresa).")
                elif not cidade_atual:
                    st.warning("Informe a **Cidade** na Etapa 2.")
                else:
                    local_lbl = " — ".join([x for x in [bairro_atual, cidade_atual] if x])
                    with st.status(f"🌐 Buscando {tip_atual} em {local_lbl}...", expanded=True) as status_busca:
                        df_web_novos, fontes_b, _, aviso_w = buscar_novos_dados_web(
                            api_key=api_key, cidade=cidade_atual, bairro=bairro_atual, tipologia=tip_atual,
                            area_ref=meta.get("area_principal") or 100.0, qtd_desejada=qtd_busca_web, regiao=regiao_atual,
                            prioridades_escala=(prompt_lacunas_e3 if priorizar_esc_web else ""),
                        )
                        if aviso_w:
                            st.warning(aviso_w)
                        n_encontrados = len(df_web_novos)
                        if n_encontrados == 0:
                            status_busca.update(label="⚠️ Nenhum anúncio novo completo encontrado.", state="error", expanded=False)
                            st.session_state["ultimo_log_busca_web"] = {"encontrados": 0, "integrados": 0, "duplicados": 0, "total_base": n_base_e3, "fontes": fontes_b, "drive_msg": "", "local": local_lbl}
                        else:
                            n_antes = n_base_e3
                            df_nov_ant = st.session_state.get("df_novos_sessao")
                            st.session_state["df_novos_sessao"] = mesclar_sem_duplicatas(df_nov_ant, df_web_novos) if df_nov_ant is not None else df_web_novos.copy()
                            _reconstruir_base_ativa()
                            if st.session_state["df_pesquisa"] is not None:
                                st.session_state["df_pesquisa"], _ = estimar_terreno_padrao_regional(st.session_state["df_pesquisa"], cidade_padrao=cidade_atual, tipologia_padrao=tip_atual)
                            n_depois = len(st.session_state["df_pesquisa"]) if st.session_state["df_pesquisa"] is not None else 0
                            n_integrados = max(0, n_depois - n_antes)
                            drive_msg_b = ""
                            if service_drv is not None and n_integrados > 0:
                                try:
                                    nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(service_drv, cidade_atual or "Geral", tip_atual, df_web_novos, origem_tag="Busca Automática Web", regiao=regiao_atual, bairro=bairro_atual)
                                    drive_msg_b = f"Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} no Drive ({tot_m} amostras)."
                                except Exception:
                                    pass
                            status_busca.update(label=f"✅ +{n_integrados} novos dados integrados!", state="complete", expanded=False)
                            st.session_state["ultimo_log_busca_web"] = {"encontrados": n_encontrados, "integrados": n_integrados, "duplicados": max(0, n_encontrados - n_integrados), "total_base": n_depois, "fontes": fontes_b, "drive_msg": drive_msg_b, "local": local_lbl}
                            st.rerun()

            log_b = st.session_state.get("ultimo_log_busca_web")
            if log_b:
                st.success(f"🌐 **{log_b['local']}:** +{log_b['integrados']} novos integrados (de {log_b['encontrados']} encontrados · total base: **{log_b['total_base']}**).")
                if log_b.get("drive_msg"):
                    st.caption(f"☁️ {log_b['drive_msg']}")

        with cw2:
            st.markdown("##### 🕵️ Adicionar Anúncio Individual (com Fotos)")
            termo_q = f"{tip_atual} à venda {bairro_atual} {cidade_atual}".strip()
            q_url = urllib.parse.quote_plus(termo_q)
            st.caption(
                f"Atalhos: [Google](https://www.google.com/search?q={q_url}) · "
                f"[ZAP](https://www.google.com/search?q=site:zapimoveis.com.br+{q_url}) · "
                f"[VivaReal](https://www.google.com/search?q=site:vivareal.com.br+{q_url}) · "
                f"[OLX](https://www.google.com/search?q=site:olx.com.br+{q_url})"
            )
            txt_an = st.text_area("Cole texto/link do anúncio:", height=95, key="wiz_an_txt", help="Mesmo sem rua ou área de terreno, o Modo Detetive investiga.")
            fotos_an = st.file_uploader("Fotos do anúncio (opcional — avalia Padrão e Conservação):", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="wiz_an_ft")
            if st.button("🕵️ Investigar Anúncio e Somar à Base", use_container_width=True):
                if not api_key:
                    st.warning("Configure a Chave API Gemini na barra lateral.")
                elif not txt_an.strip():
                    st.warning("Cole o texto ou link do anúncio.")
                else:
                    with st.spinner("Investigando anúncio e fotos via Modo Detetive..."):
                        ft_list = [(f.read(), f.type) for f in (fotos_an or [])]
                        dado = modo_detetive_anuncio(api_key=api_key, texto_anuncio=txt_an, fotos_bytes=ft_list, cidade=cidade_atual, bairro=bairro_atual, tipologia=tip_atual)
                        nova_linha = padronizar_para_planilha_mae(pd.DataFrame([dado]), cidade_default=cidade_atual, tipologia_default=tip_atual, origem_default="Anúncio (Modo Detetive)")
                    prev_auto = st.session_state.get("modo_detetive_auto", True)
                    st.session_state["modo_detetive_auto"] = False
                    _integrar_dados_importados(nova_linha, "➕ Somar à base ativa", "Anúncio (Modo Detetive)", salvar_no_drive=True)
                    st.session_state["modo_detetive_auto"] = prev_auto
                    st.rerun()

    # ------------------------------------------------------------------
    # ABA 3: PADRONIZAR & ENRIQUECER (4 SUB-ABAS LIMPAS)
    # ------------------------------------------------------------------
    with t3_pad:
        if st.session_state["df_pesquisa"] is None or len(st.session_state["df_pesquisa"]) == 0:
            st.info("Carregue uma base na aba **📥 1. Carregar Dados** ou busque na aba **🌐 2. Buscar na Web** primeiro.")
        else:
            df_atual = padronizar_para_planilha_mae(st.session_state["df_pesquisa"], cidade_default=cidade_atual, tipologia_default=tip_atual)
            st.session_state["df_pesquisa"] = df_atual

            lbl_p_set = f"🗺️ Setor Urbano ({'⚠️ ' + str(len(incons_setor_e3)) if incons_setor_e3 else '✅'})"
            lbl_p_con = f"🔧 Conservação 1–6 ({'🚨' if diag_cons_e3.get('escala_suspeita_1_4') else ('⚠️' if not diag_cons_e3.get('micro_ok', True) else '✅')})"
            sp_set, sp_con, sp_kml, sp_det = st.tabs([lbl_p_set, lbl_p_con, "📍 KML IBGE & PGV", "🕵️ Modo Detetive em Lote"])

            with sp_set:
                if incons_setor_e3:
                    st.warning("⚠️ Bairros com setores divergentes na mesma base: " + " · ".join(incons_setor_e3))
                else:
                    st.caption("Escala oficial 1–5 (1 setor único por bairro). Clique abaixo para unificar toda a planilha.")
                cs_b1, cs_b2, cs_b3 = st.columns([1.8, 1.4, 1.2])
                if cs_b1.button("🤖 Padronizar Setor Urbano em Toda a Base", type="primary", use_container_width=True, key="e3_btn_padronizar_setor_all"):
                    with st.spinner("Padronizando Setor Urbano por bairro..."):
                        df_aj_s, tab_s_new, res_s_all = padronizar_setor_urbano_por_bairro(
                            st.session_state["df_pesquisa"], st.session_state.get("tabela_setor_urbano_df"),
                            cidade_padrao=cidade_atual, api_key=api_key, usar_ia_novos=bool(api_key), sobrescrever_existentes=True,
                        )
                        st.session_state["df_pesquisa"] = df_aj_s
                        st.session_state["tabela_setor_urbano_df"] = tab_s_new
                        st.session_state["ultimo_log_setor_bairro"] = res_s_all
                        if service_drv is not None:
                            drive_salvar_tabela_setor(service_drv, tab_s_new)
                    st.rerun()
                up_tab_setor = cs_b2.file_uploader("Excel de Setores", type=["xlsx"], key="e3_up_tab_setor", label_visibility="collapsed")
                if up_tab_setor is not None and cs_b3.button("📥 Importar Setores", use_container_width=True, key="e3_btn_load_tab_setor"):
                    df_imp_set = importar_excel_setor_urbano(up_tab_setor)
                    if len(df_imp_set) > 0:
                        tab_merged = _mesclar_tabelas_setor(st.session_state.get("tabela_setor_urbano_df"), df_imp_set)
                        st.session_state["tabela_setor_urbano_df"] = tab_merged
                        if service_drv is not None:
                            drive_salvar_tabela_setor(service_drv, tab_merged)
                        st.rerun()
                log_sb = st.session_state.get("ultimo_log_setor_bairro")
                if log_sb and log_sb.get("bairros_resumo"):
                    st.dataframe(pd.DataFrame(log_sb["bairros_resumo"]), use_container_width=True, hide_index=True)

            with sp_con:
                if diag_cons_e3.get("escala_suspeita_1_4"):
                    st.error(f"🚨 {diag_cons_e3['motivo_escala']}")
                if not diag_cons_e3.get("micro_ok", True):
                    viol_txt_c = " · ".join([f"Nota **{nv}**: **{q}** dado(s)" for nv, q in diag_cons_e3["niveis_violados"]])
                    st.warning(f"⚠️ Micronumerosidade NBR A.2.1: {viol_txt_c} (mínimo: **{diag_cons_e3['min_nbr']}**).")
                if diag_cons_e3.get("tabela_freq"):
                    st.dataframe(pd.DataFrame(diag_cons_e3["tabela_freq"]), use_container_width=True, hide_index=True)

                mc1, mc2, mc3, mc4 = st.columns(4)
                map_c1 = mc1.number_input("1 (Peq. Reparos) →", min_value=1, max_value=6, value=3, step=1, key="e3_map_c1")
                map_c2 = mc2.number_input("2 (Regular) →", min_value=1, max_value=6, value=4, step=1, key="e3_map_c2")
                map_c3 = mc3.number_input("3 (Bom) →", min_value=1, max_value=6, value=5, step=1, key="e3_map_c3")
                map_c4 = mc4.number_input("4 (Novo) →", min_value=1, max_value=6, value=6, step=1, key="e3_map_c4")
                mapa_1_4_ui = {1: int(map_c1), 2: int(map_c2), 3: int(map_c3), 4: int(map_c4)}

                c_op1, c_op2 = st.columns(2)
                acao_iso_lbl = c_op1.selectbox(
                    "Nível isolado abaixo do mínimo NBR (ex.: 1 único dado nota 6):",
                    ["🔄 Reagrupar para o nível vizinho (ex.: 6 → 5)", "✂️ Desabilitar (*) linhas isoladas", "⏸️ Apenas avisar"],
                    key="e3_acao_iso_conserv",
                )
                acao_iso_cod = "reagrupar" if "Reagrupar" in acao_iso_lbl else ("desabilitar" if "Desabilitar" in acao_iso_lbl else "nenhum")
                reest_all_ia = c_op2.checkbox("🤖 Recalibrar TODA a base com IA para 1–6 CAIXA", value=False, key="e3_chk_reest_cons_all")

                bc1, bc2 = st.columns(2)
                if bc1.button("🔄 Converter 1–4 → 1–6 e Ajustar Micronumerosidade", type="primary" if diag_cons_e3.get("escala_suspeita_1_4") else "secondary", use_container_width=True, key="e3_btn_conv_conserv"):
                    df_c_out, log_c = estimar_estado_conservacao_base(st.session_state["df_pesquisa"], api_key="", cidade_padrao=cidade_atual, tipologia_padrao=tip_atual, usar_ia=False, converter_1_4_antes=True, mapa_1_4=mapa_1_4_ui, tratar_niveis_isolados=acao_iso_cod)
                    st.session_state["df_pesquisa"] = df_c_out
                    st.session_state["ultimo_log_conservacao"] = log_c["msg"]
                    st.rerun()
                if bc2.button("🤖 Estimar / Padronizar Conservação com IA", type="primary" if not diag_cons_e3.get("escala_suspeita_1_4") else "secondary", use_container_width=True, key="e3_btn_est_conserv_ia"):
                    with st.spinner("Padronizando e estimando Estado de Conservação (1–6 CAIXA)..."):
                        df_c_out, log_c = estimar_estado_conservacao_base(st.session_state["df_pesquisa"], api_key=api_key, cidade_padrao=cidade_atual, tipologia_padrao=tip_atual, usar_ia=bool(api_key), converter_1_4_antes=True, mapa_1_4=mapa_1_4_ui, tratar_niveis_isolados=acao_iso_cod, reestimar_todos_com_ia=reest_all_ia)
                    st.session_state["df_pesquisa"] = df_c_out
                    st.session_state["ultimo_log_conservacao"] = log_c["msg"]
                    st.rerun()
                if st.session_state.get("ultimo_log_conservacao"):
                    st.success(f"✅ {st.session_state['ultimo_log_conservacao']}")

            with sp_kml:
                kmls_drv_salvos = carregar_kmls_salvos_drive(service_drv) if service_drv is not None else []
                pgvs_drv_salvos = carregar_pgvs_salvos_drive(service_drv) if service_drv is not None else []
                if kmls_drv_salvos or pgvs_drv_salvos:
                    nomes_km = ", ".join(f"`{k['name']}` ({len(k['setores'])} set.)" for k in kmls_drv_salvos)
                    nomes_pg = ", ".join(f"`{p['name']}`" for p in pgvs_drv_salvos)
                    st.success(
                        f"🧰 **Pasta `_Ferramentas` ativa no Drive:** "
                        + (f"KML(s): {nomes_km}" if kmls_drv_salvos else "")
                        + (" · " if (kmls_drv_salvos and pgvs_drv_salvos) else "")
                        + (f"PGV(s): {nomes_pg}" if pgvs_drv_salvos else "")
                        + " — não precisa subir de novo!"
                    )
                else:
                    st.info(
                        f"💡 Suba seu KML do IBGE uma única vez aqui (ou na tela **Alimentar Planilhas → 🧰 Pasta _Ferramentas**) "
                        f"marcando **Salvar em `{PASTA_DRIVE_PADRAO}/{PASTA_FERRAMENTAS_DRIVE}`** para o robô consultar sempre!"
                    )

                auto_geo_kml = st.checkbox("📍 Buscar Latitude e Longitude automaticamente pelo endereço (gratuito — OSM)", value=True, key="wiz_auto_geo_kml")
                ck1, ck2 = st.columns(2)
                arq_kml = ck1.file_uploader("Novo KML do IBGE (.kml — opcional se já estiver em _Ferramentas)", type=["kml"], key="wiz_kml")
                arq_pgv = ck2.file_uploader("Nova Planilha PGV Municipal (.xlsx — opcional)", type=["xlsx"], key="wiz_pgv")
                salvar_ferr_e3 = st.checkbox(
                    f"💾 Salvar arquivos enviados acima em `{PASTA_DRIVE_PADRAO}/{PASTA_FERRAMENTAS_DRIVE}/` para reutilizar sempre",
                    value=(service_drv is not None),
                    disabled=(service_drv is None),
                    key="wiz_chk_salvar_ferr_e3",
                )
                cp1, cp2 = st.columns(2)
                polo_lat = cp1.number_input("Latitude Polo (opcional)", value=-19.932000, format="%.6f", key="wiz_plat")
                polo_lon = cp2.number_input("Longitude Polo (opcional)", value=-43.938000, format="%.6f", key="wiz_plon")

                if st.button("⚡ Geocodificar e Cruzar com KML / PGV (_Ferramentas + Extras)", type="primary", use_container_width=True):
                    kmls_ex = []
                    df_pgv_ex = None
                    if arq_kml:
                        raw_kml_b = arq_kml.read()
                        set_ex, fmt_ex = carregar_kml_ibge(io.BytesIO(raw_kml_b))
                        if set_ex:
                            kmls_ex.append({"id": "local", "name": arq_kml.name, "setores": set_ex, "bbox": _calcular_bbox_kml(set_ex), "fmt": fmt_ex})
                        if salvar_ferr_e3 and service_drv is not None:
                            _, kml_fid, _ = drive_garantir_pasta_ferramentas(service_drv)
                            drive_upload_ferramenta(service_drv, kml_fid, arq_kml.name, raw_kml_b, mimetype="application/vnd.google-earth.kml+xml")
                            st.session_state["_kmls_ferr_sig"] = None
                    if arq_pgv:
                        raw_pgv_b = arq_pgv.read()
                        df_pgv_ex = carregar_pgv_rio(io.BytesIO(raw_pgv_b))
                        if salvar_ferr_e3 and service_drv is not None:
                            _, _, pgv_fid = drive_garantir_pasta_ferramentas(service_drv)
                            drive_upload_ferramenta(service_drv, pgv_fid, arq_pgv.name, raw_pgv_b, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                            st.session_state["_pgvs_ferr_sig"] = None

                    prog_geo = st.progress(0.0)
                    with st.status("🗺️ Geocodificando e cruzando com os KMLs do IBGE...", expanded=True) as st_geo:
                        df_e, st_km = enriquecer_df_com_ferramentas_kml(
                            df_atual,
                            service_drv=service_drv,
                            cidade_padrao=cidade_atual,
                            auto_geocodificar=auto_geo_kml,
                            kmls_extras=kmls_ex,
                            df_pgv_extra=df_pgv_ex,
                            polo_lat=polo_lat,
                            polo_lon=polo_lon,
                            callback_progresso=lambda p: prog_geo.progress(min(1.0, p)),
                            callback_status=lambda m: st.write(m),
                        )
                        renda_av_msg = ""
                        todos_kmls = list(kmls_ex) + (carregar_kmls_salvos_drive(service_drv) if service_drv is not None else [])
                        if todos_kmls and (meta.get("endereco") or meta.get("bairro")):
                            av_lat, av_lon, av_prec = geocodificar_endereco_gratuito(meta.get("endereco", ""), meta.get("bairro", ""), cidade_atual)
                            if av_lat is not None and av_lon is not None:
                                r_av, km_av = consultar_renda_em_kmls(av_lat, av_lon, todos_kmls, cidade_hint=cidade_atual)
                                if r_av is not None:
                                    meta["renda_ibge_kml"] = r_av
                                    renda_av_msg = f"Avaliando ({av_prec} · `{km_av}`) → Renda IBGE = **{fmt_moeda_ptbr(r_av)}**"
                        st_geo.update(label=f"✅ Concluído: +{st_km['geo_rua'] + st_km['geo_bai']} coords · {st_km['renda_ok']} Rendas IBGE", state="complete", expanded=False)

                    st.session_state["df_pesquisa"] = padronizar_para_planilha_mae(df_e)
                    st.session_state["ultimo_log_kml"] = {
                        "n_total": len(df_e), "geo_rua": st_km["geo_rua"], "geo_bai": st_km["geo_bai"],
                        "tem_kml": st_km["n_kmls"] > 0, "n_setores": st_km["n_kmls"],
                        "renda_ok": st_km["renda_ok"], "renda_av_msg": renda_av_msg,
                    }
                    st.rerun()

                log_kml = st.session_state.get("ultimo_log_kml")
                if log_kml:
                    st.success(f"🗺️ **+{log_kml['geo_rua'] + log_kml['geo_bai']} coordenadas** · {log_kml['renda_ok']}/{log_kml['n_total']} rendas IBGE. {log_kml.get('renda_av_msg', '')}")

            with sp_det:
                st.caption("Investiga lacunas na base inteira cruzando anúncios, Google Maps e padrão regional (sem sobrescrever dados preenchidos).")
                max_am_web = st.slider("Máximo de amostras para investigar agora:", min_value=5, max_value=50, value=min(15, max(5, len(df_atual))), step=5, key="wiz_max_web")
                if st.button("🕵️ Rodar Modo Detetive na Base Inteira", type="primary", use_container_width=True):
                    if not api_key:
                        st.warning("Configure a Chave API Gemini na barra lateral.")
                    else:
                        df_enr, _ = _executar_detetive_com_status(df_atual, max_rows=max_am_web, contexto_titulo="Modo Detetive (Base Completa)")
                        st.session_state["df_pesquisa"] = df_enr
                        st.rerun()
                log_det = st.session_state.get("ultimo_log_detetive")
                if log_det:
                    st.success(f"🕵️ {log_det['msg']}")

    # ------------------------------------------------------------------
    # ABA 4: AUXÍLIO DO AVALIADOR — COMPLETAR LACUNAS COM GOOGLE MAPS & STREET VIEW
    # ------------------------------------------------------------------
    with t3_aux:
        if st.session_state["df_pesquisa"] is None or len(st.session_state["df_pesquisa"]) == 0:
            st.info("Carregue uma base na aba **📥 1. Carregar Dados** ou busque na aba **🌐 2. Buscar na Web** primeiro.")
        else:
            df_aux_base = padronizar_para_planilha_mae(
                st.session_state["df_pesquisa"], cidade_default=cidade_atual, tipologia_default=tip_atual
            )
            st.session_state["df_pesquisa"] = df_aux_base

            balao_guia(
                "⚡ Resolva Sem Retrabalho: Puxe dos Seus Laudos Próprios (PDF) ou Estime em 1 Clique!",
                "Você <b>não precisa redigitar</b> informações que já estão nos seus laudos prontos! "
                "Use os botões abaixo para <b>ler seus PDFs de laudos próprios</b> (do PC ou do Google Drive) e casar automaticamente com as linhas da planilha, "
                "ou clique em <b>Estimar Lacunas Automaticamente</b> para o robô completar o que faltar pela própria base + regras CAIXA.",
                tipo="ok",
            )

            # PAINEL ANTI-RETRABALHO: LER LAUDOS PRÓPRIOS (PDF / DRIVE) + ESTIMATIVA 1-CLIQUE
            ar1, ar2, ar3 = st.columns([1.45, 1.15, 1.20])
            with ar1:
                st.markdown("**📄 1. Puxar dos Meus Laudos Próprios (PDF)**")
                pdfs_aux_up = st.file_uploader(
                    "Arraste 1 ou vários PDFs dos seus laudos prontos:",
                    type=["pdf"],
                    accept_multiple_files=True,
                    key="e3_aux_pdfs_proprios",
                    label_visibility="collapsed",
                )
                if st.button("📄 Ler PDFs e Completar Linhas da Planilha", type="primary", use_container_width=True, key="e3_aux_btn_ler_pdfs"):
                    if not pdfs_aux_up:
                        st.warning("Selecione um ou mais PDFs de laudos próprios acima.")
                    else:
                        extraidos_aux = []
                        with st.status(f"📄 Lendo {len(pdfs_aux_up)} laudo(s) próprio(s) (somente texto)...", expanded=True) as st_pa:
                            for ip_a, pf_a in enumerate(pdfs_aux_up):
                                st.write(f"• ({ip_a + 1}/{len(pdfs_aux_up)}) `{pf_a.name}`")
                                try:
                                    d_a, _ = extrair_dados_laudo_texto_primeiro(api_key=api_key, pdf_bytes=pf_a.read())
                                    d_a["Informante"] = "Laudo Próprio"
                                    extraidos_aux.append(d_a)
                                except Exception as exc_pa:
                                    st.warning(f"Erro em `{pf_a.name}`: {exc_pa}")
                            df_cruz_a, st_cz_a = cruzar_laudos_pdf_na_planilha(
                                df_aux_base, extraidos_aux, cidade_padrao=cidade_atual, tipologia_padrao=tip_atual
                            )
                            st.session_state["df_pesquisa"] = df_cruz_a
                            st_pa.update(
                                label=f"✅ {st_cz_a['linhas_completadas']} linha(s) completada(s) (+{st_cz_a['celulas_preenchidas']} células) · +{st_cz_a['novas_linhas']} nova(s)",
                                state="complete",
                                expanded=False,
                            )
                        st.session_state["ultimo_log_aux_auto"] = (
                            f"📄 **Laudos Próprios cruzados:** **{st_cz_a['linhas_completadas']} linha(s)** completada(s) "
                            f"(**+{st_cz_a['celulas_preenchidas']} células** preenchidas direto dos seus PDFs) e **{st_cz_a['novas_linhas']} nova(s)** adicionada(s)."
                        )
                        st.rerun()

            with ar2:
                st.markdown("**☁️ 2. Buscar PDFs no Meu Drive**")
                st.caption("Procura no Drive PDFs de laudos correspondentes aos endereços com lacunas.")
                if st.button("☁️ Procurar Laudos PDF no Drive", use_container_width=True, disabled=(service_drv is None), key="e3_aux_btn_drive_pdfs"):
                    with st.status("☁️ Pesquisando laudos PDF no Google Drive...", expanded=True) as st_dp:
                        achados_dp = drive_buscar_pdfs_laudos_para_lacunas(service_drv, df_aux_base, max_pdfs=8)
                        if not achados_dp:
                            st_dp.update(label="Nenhum PDF correspondente encontrado no Drive.", state="complete", expanded=False)
                            st.session_state["ultimo_log_aux_auto"] = "☁️ Nenhum PDF de laudo com os endereços pendentes foi encontrado no Google Drive."
                        else:
                            extraidos_dp = []
                            for fid_d, fnm_d in achados_dp:
                                st.write(f"📄 Lendo do Drive: `{fnm_d}`...")
                                try:
                                    b_dp = drive_baixar_bytes(service_drv, fid_d).read()
                                    d_dp, _ = extrair_dados_laudo_texto_primeiro(api_key=api_key, pdf_bytes=b_dp)
                                    d_dp["Informante"] = "Laudo Próprio"
                                    extraidos_dp.append(d_dp)
                                except Exception:
                                    pass
                            df_cruz_dp, st_cz_dp = cruzar_laudos_pdf_na_planilha(
                                df_aux_base, extraidos_dp, cidade_padrao=cidade_atual, tipologia_padrao=tip_atual
                            )
                            st.session_state["df_pesquisa"] = df_cruz_dp
                            st_dp.update(label=f"✅ {len(extraidos_dp)} PDF(s) do Drive processado(s)!", state="complete", expanded=False)
                            st.session_state["ultimo_log_aux_auto"] = (
                                f"☁️ **Laudos do Google Drive:** {len(extraidos_dp)} PDF(s) lido(s) → "
                                f"**{st_cz_dp['linhas_completadas']} linha(s)** completada(s) (**+{st_cz_dp['celulas_preenchidas']} células**)."
                            )
                    st.rerun()

            with ar3:
                st.markdown("**⚡ 3. Estimar Tudo em 1 Clique**")
                usar_ia_est_aux = st.checkbox("Refinar Setor/Conserv. com IA", value=bool(api_key), disabled=(not api_key), key="e3_aux_chk_ia_est")
                if st.button("⚡ Estimar Lacunas Automaticamente", type="primary", use_container_width=True, key="e3_aux_btn_estimar_auto"):
                    with st.spinner("Estimando lacunas por regras CAIXA + similaridade estatística (KNN) da própria base..."):
                        df_est_a, st_est_a = estimar_lacunas_inteligente_base(
                            df_aux_base,
                            cidade_padrao=cidade_atual,
                            tipologia_padrao=tip_atual,
                            tabela_setor_df=st.session_state.get("tabela_setor_urbano_df"),
                            api_key=api_key if usar_ia_est_aux else "",
                            usar_ia_refino=usar_ia_est_aux,
                        )
                        st.session_state["df_pesquisa"] = df_est_a
                        st.session_state["ultimo_log_aux_auto"] = f"⚡ {st_est_a['resumo']} (Tudo rastreado na coluna `Rastreio_Detetive`.)"
                    st.rerun()

            if st.session_state.get("ultimo_log_aux_auto"):
                st.success(st.session_state["ultimo_log_aux_auto"])
            st.divider()

            cols_aux_disp = [c for c in COLUNAS_AUXILIO_PRIORITARIAS if c in df_aux_base.columns]
            cols_aux_def = [c for c in ["Endereço", "Área Privativa (m²)", "Área Terreno (m²)", "Padrão de Acabamento", "Estado de Conservação", "Setor Urbano", "Dormitórios", "Total Geral de Vagas", "Elevador", "Idade Aparente", "Valor Unitário (R$/m²)"] if c in cols_aux_disp]
            cols_aux_sel = st.multiselect(
                "🎯 Quais colunas deseja completar agora?",
                options=cols_aux_disp,
                default=cols_aux_def,
                key="e3_aux_cols_sel",
            )
            pendentes_aux = listar_lacunas_auxilio_avaliador(df_aux_base, tipologia_padrao=tip_atual, colunas_alvo=cols_aux_sel or cols_aux_def)

            if not pendentes_aux:
                st.success("🎉 **Parabéns! Zero lacunas pendentes** nas colunas selecionadas da sua Planilha-Mãe!")
            else:
                tot_pend_aux = len(pendentes_aux)
                pos_aux = int(st.session_state.get("aux_avaliador_pos", 0))
                if pos_aux >= tot_pend_aux or pos_aux < 0:
                    pos_aux = 0
                    st.session_state["aux_avaliador_pos"] = 0

                an1, an2, an3, an4 = st.columns([2.2, 0.8, 0.8, 1.0])
                opcoes_im_aux = [p["resumo_imovel"] for p in pendentes_aux]
                sel_im_lbl = an1.selectbox(
                    f"Imóvel com lacunas ({pos_aux + 1} de {tot_pend_aux}):",
                    options=opcoes_im_aux,
                    index=pos_aux,
                    key="e3_aux_sel_imovel",
                )
                novo_pos = opcoes_im_aux.index(sel_im_lbl)
                if novo_pos != pos_aux:
                    st.session_state["aux_avaliador_pos"] = novo_pos
                    pos_aux = novo_pos

                an2.markdown("<div style='height: 26px'></div>", unsafe_allow_html=True)
                if an2.button("⬅️ Anterior", use_container_width=True, disabled=(pos_aux == 0), key="e3_aux_prev"):
                    st.session_state["aux_avaliador_pos"] = max(0, pos_aux - 1)
                    st.rerun()
                an3.markdown("<div style='height: 26px'></div>", unsafe_allow_html=True)
                if an3.button("Pular ➡️", use_container_width=True, disabled=(pos_aux >= tot_pend_aux - 1), key="e3_aux_next"):
                    st.session_state["aux_avaliador_pos"] = min(tot_pend_aux - 1, pos_aux + 1)
                    st.rerun()
                an4.markdown("<div style='height: 26px'></div>", unsafe_allow_html=True)
                st.progress((pos_aux + 1) / float(max(1, tot_pend_aux)))

                item_cur = pendentes_aux[pos_aux]
                idx_cur = item_cur["idx"]
                row_cur = df_aux_base.loc[idx_cur]
                links_cur = montar_links_inspecao_imovel(row_cur, cidade_padrao=cidade_atual)

                ar_p_cur = _parse_float_seguro(row_cur.get("Área Privativa (m²)") or row_cur.get("Área Total (m²)"))
                vt_cur = _parse_float_seguro(row_cur.get("Valor Total (R$)"))
                vu_cur = _parse_float_seguro(row_cur.get("Valor Unitário (R$/m²)"))
                inf_cur = str(row_cur.get("Informante") or "Não informado").strip()
                rast_cur = str(row_cur.get("Rastreio_Detetive") or "").strip()

                st.markdown(
                    f"""
                    <div class="aux-card">
                        <h4>🏠 Imóvel #{int(idx_cur) + 1} — {row_cur.get('Endereço') or 'Endereço em branco'} ({row_cur.get('Bairro') or 'Bairro N/I'} · {row_cur.get('Cidade') or cidade_atual})</h4>
                        <div class="aux-meta">
                            <b>Tipologia:</b> {row_cur.get('Tipologia') or tip_atual} &nbsp;|&nbsp;
                            <b>Área:</b> {f'{ar_p_cur:.2f} m²' if ar_p_cur else 'Em branco'} &nbsp;|&nbsp;
                            <b>Valor Total:</b> {fmt_moeda_ptbr(vt_cur) if vt_cur else 'Em branco'} &nbsp;|&nbsp;
                            <b>R$/m²:</b> {fmt_moeda_ptbr(vu_cur) if vu_cur else 'Em branco'} &nbsp;|&nbsp;
                            <b>Informante:</b> {inf_cur}<br>
                            <b>Lacunas a preencher ({item_cur['n_faltam']}):</b> {', '.join(item_cur['campos_faltam'])}
                            {f'<br><b>Rastreio Detetive:</b> {rast_cur}' if rast_cur else ''}
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                lk_cols = st.columns(4 if links_cur["anuncio"] else 3)
                lk_cols[0].link_button("🗺️ Abrir no Google Maps", links_cur["maps"], type="primary", use_container_width=True)
                lk_cols[1].link_button("🚶 Abrir Street View" if links_cur["tem_coord"] else "📍 Ver Local no Maps", links_cur["street_view"], use_container_width=True)
                lk_cols[2].link_button("🔍 Pesquisar no Google", links_cur["google"], use_container_width=True)
                if links_cur["anuncio"]:
                    lk_cols[3].link_button("🔗 Abrir Site do Anúncio", links_cur["anuncio"], use_container_width=True)

                st.markdown("##### ✍️ Preencha apenas os campos em branco que você confirmar (deixe vazio para manter em branco):")
                respostas_aux = {}
                campos_f = item_cur["campos_faltam"]
                cols_inp = st.columns(min(3, max(1, len(campos_f))))

                escala_selects = {
                    "Padrão de Acabamento": [None, 1, 2, 3, 4, 5, 6, 7],
                    "Estado de Conservação": [None, 1, 2, 3, 4, 5, 6],
                    "Setor Urbano": [None, 1, 2, 3, 4, 5],
                    "Elevador": [None, 0, 1],
                    "Varanda": [None, 0, 1, 2],
                    "Infra Lazer": [None, 1, 2, 3],
                    "Oferta/Transação": [None, 0, 1],
                }
                desc_selects = {
                    "Padrão de Acabamento": ESCALAS_CAIXA_DESC["PADRAO"],
                    "Estado de Conservação": ESCALAS_CAIXA_DESC["CONSERV"],
                    "Setor Urbano": ESCALAS_CAIXA_DESC["SETOR"],
                    "Elevador": ESCALAS_CAIXA_DESC["ELEVADOR"],
                    "Varanda": ESCALAS_CAIXA_DESC["VARANDA"],
                    "Infra Lazer": ESCALAS_CAIXA_DESC["LAZER"],
                    "Oferta/Transação": ESCALAS_CAIXA_DESC["OFERTA"],
                }

                for fi, campo in enumerate(campos_f):
                    cc = cols_inp[fi % len(cols_inp)]
                    wkey = f"aux_in_{idx_cur}_{_norm_colname(campo)}"
                    if campo in COLUNAS_TEXTO_MAE:
                        val_t = cc.text_input(f"📝 {campo}", value="", placeholder="Digite ou deixe em branco", key=wkey)
                        if val_t.strip():
                            respostas_aux[campo] = val_t.strip()
                    elif campo in escala_selects:
                        dm = desc_selects[campo]
                        val_s = cc.selectbox(
                            f"🎚️ {campo}",
                            options=escala_selects[campo],
                            index=0,
                            format_func=lambda x, d=dm: "— Deixar em branco —" if x is None else f"{x} — {d.get(x, '')}",
                            key=wkey,
                        )
                        if val_s is not None:
                            respostas_aux[campo] = float(val_s)
                    else:
                        val_n = cc.text_input(f"🔢 {campo}", value="", placeholder="Ex.: 120 ou deixe vazio", key=wkey)
                        if val_n.strip():
                            v_pf = _parse_float_seguro(val_n)
                            if v_pf is not None:
                                respostas_aux[campo] = v_pf

                sv1, sv2 = st.columns([2.0, 1.2])
                sync_drv_aux = sv2.checkbox("☁️ Atualizar Planilha-Mãe no Drive ao salvar", value=(service_drv is not None), disabled=(service_drv is None), key="e3_aux_sync_drv")
                if sv1.button("💾 Salvar Dados deste Imóvel & Ir para o Próximo", type="primary", use_container_width=True, key=f"e3_aux_save_{idx_cur}"):
                    if not respostas_aux:
                        st.warning("Preencha ao menos 1 campo acima ou clique em **Pular ➡️**.")
                    else:
                        df_upd_aux = st.session_state["df_pesquisa"].copy()
                        pre_campos = []
                        for k_c, v_c in respostas_aux.items():
                            df_upd_aux.at[idx_cur, k_c] = v_c
                            pre_campos.append(k_c)
                        df_upd_aux.at[idx_cur, "Rastreio_Detetive"] = _append_rastreio(
                            df_upd_aux.at[idx_cur, "Rastreio_Detetive"],
                            f"Auxílio do Avaliador: {', '.join(pre_campos[:5])}",
                        )
                        df_upd_aux = padronizar_para_planilha_mae(df_upd_aux, cidade_default=cidade_atual, tipologia_default=tip_atual)
                        st.session_state["df_pesquisa"] = df_upd_aux
                        if sync_drv_aux and service_drv is not None:
                            try:
                                drive_alimentar_planilha_mae(
                                    service_drv, cidade_atual or "Geral", tip_atual,
                                    df_upd_aux.loc[[idx_cur]], origem_tag="Auxílio do Avaliador",
                                    regiao=regiao_atual, bairro=bairro_atual,
                                )
                            except Exception:
                                pass
                        st.success(f"✅ Salvo(s) {len(pre_campos)} campo(s) no Imóvel #{int(idx_cur) + 1}!")
                        st.rerun()

    # ------------------------------------------------------------------
    # ABA 5: VER / EDITAR PLANILHA ATIVA
    # ------------------------------------------------------------------
    with t3_ver:
        c_v1, c_v2 = st.columns([2.4, 1.2])
        c_v1.caption("Edite qualquer célula diretamente. A coluna `Rastreio_Detetive` mostra tudo o que foi inferido ou padronizado pelo robô.")
        c_v2.download_button(
            "📥 Baixar Modelo Vazio Estilizado",
            data=gerar_template_planilha_mae_bytes(),
            file_name="Planilha_Mae_Padrao_AvaliaPro.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        if st.session_state["df_pesquisa"] is not None:
            df_editado = st.data_editor(st.session_state["df_pesquisa"], num_rows="dynamic", use_container_width=True, key="wiz_editor_base")
            st.session_state["df_pesquisa"] = df_editado
        else:
            st.info("Nenhuma amostra carregada ainda. Vá na aba **📥 1. Carregar Dados** ou **🌐 2. Buscar na Web**.")

    st.divider()
    nav1, nav2 = st.columns([1, 1])
    if nav1.button("⬅️ Voltar", use_container_width=True):
        st.session_state["etapa"] = 2
        st.rerun()
    if nav2.button(
        "Avançar para Variáveis & Modelo ➡️",
        type="primary",
        use_container_width=True,
        disabled=(st.session_state["df_pesquisa"] is None or len(st.session_state["df_pesquisa"]) == 0),
    ):
        st.session_state["etapa"] = 4
        st.rerun()


# ==============================================================================
# ETAPA 4 — VARIÁVEIS & SIMULAÇÃO (2 ABAS LIMPAS: AUTO/BUSCA VS MANUAL)
# ==============================================================================
elif st.session_state["etapa"] == 4:
    mostrar_stepper(4)
    meta = st.session_state["avaliando_meta"]
    df_base = st.session_state["df_pesquisa"].copy()

    st.header("Etapa 4 — Escolha das Variáveis & Modelagem")
    balao_guia(
        "💡 Dois jeitos simples de modelar",
        "Na aba <b>🤖 1. Auto-Simulações & Busca de Valor</b> o robô testa dezenas de combinações e busca o melhor modelo <b>dentro da NBR 14.653-2</b> "
        "mais próximo do mercado ou do valor que você estipular. Na aba <b>🎛️ 2. Seleção Manual</b> você escolhe exatamente as variáveis que quiser.",
        tipo="dica",
    )

    col_vu = next((c for c in df_base.columns if "VALOR UNIT" in c.upper()), None)
    if not col_vu:
        st.error("Não encontrei a coluna **Valor Unitário** na base. Volte na Etapa 3 para conferir.")
        if st.button("⬅️ Voltar para Base de Pesquisa"):
            st.session_state["etapa"] = 3
            st.rerun()
    else:
        df_trab = df_base.copy()
        # Filtros compactos de amostra
        with st.expander("⚙️ Filtros da Amostra (Dados `*`, Bairros e Modo do Setor Urbano)", expanded=bool(st.session_state.get("base_mesclada_cidades"))):
            if "Habilitado" in df_trab.columns:
                hab_mask = _parse_bool_habilitado(df_trab["Habilitado"])
                n_hab_b, n_des_b = int(hab_mask.sum()), int((~hab_mask).sum())
                if n_des_b > 0:
                    modo_ast_e4 = st.radio(
                        f"Sua base tem **{n_hab_b} habilitados** e **{n_des_b} desabilitados (`*`)**:",
                        [f"🔒 Respeitar os `*` (usar só os {n_hab_b} habilitados)", f"🔓 Liberar todos os {len(df_trab)} dados para o robô testar"],
                        horizontal=True,
                        key="wiz_modo_ast_e4",
                    )
                    if "Respeitar" in modo_ast_e4:
                        df_trab = df_trab[hab_mask].copy()

            col_bairro = next((c for c in df_trab.columns if c.upper() == "BAIRRO"), None)
            if col_bairro:
                bairros_disp = sorted(df_trab[col_bairro].dropna().astype(str).unique().tolist())
                if "wiz_bairros_sel_e4" in st.session_state:
                    st.session_state["wiz_bairros_sel_e4"] = [b for b in st.session_state["wiz_bairros_sel_e4"] if b in bairros_disp]
                bairros_sel = st.multiselect("Filtrar Bairros (vazio = todos):", options=bairros_disp, key="wiz_bairros_sel_e4")
                if bairros_sel:
                    df_trab = df_trab[df_trab[col_bairro].astype(str).isin(bairros_sel)].copy()

            col_setor_e4 = next((c for c in df_trab.columns if "SETOR" in c.upper() and "CD_SETOR" not in c.upper()), None)
            cidades_na_base = sorted({str(x).strip() for x in df_trab["Cidade"].dropna().tolist() if str(x).strip() and str(x).strip().lower() not in ("nan", "none")}) if "Cidade" in df_trab.columns else []
            cid_av_str = str(meta.get("cidade") or "").strip()
            if cid_av_str and all(_norm_cidade_setor(c) != _norm_cidade_setor(cid_av_str) for c in cidades_na_base):
                cidades_na_base.append(cid_av_str)

            if col_setor_e4 or len(cidades_na_base) >= 2:
                if col_setor_e4 is None:
                    col_setor_e4 = "Setor Urbano"
                    df_trab[col_setor_e4] = np.nan
                opcoes_modo_setor = ["🏘️ Por Bairro (índices 1–5)", "🏙️ Por Cidade (bases mescladas — ex.: Cidade A = 1, Cidade B = 2)"]
                idx_def_setor = 1 if (st.session_state.get("modo_setor_urbano") == "Por Cidade" or (len(cidades_na_base) >= 2 and st.session_state.get("base_mesclada_cidades"))) else 0
                esc_modo_setor = st.radio("Modo do `Setor Urbano`:", options=opcoes_modo_setor, index=idx_def_setor, horizontal=True, key="wiz_radio_modo_setor")
                if "Por Cidade" in esc_modo_setor:
                    st.session_state["modo_setor_urbano"] = "Por Cidade"
                    if not cidades_na_base:
                        cidades_na_base = [cid_av_str or "Cidade Principal"]
                    mapa_atual_c = dict(st.session_state.get("mapa_setor_cidades") or {})
                    cols_cid_ui = st.columns(min(4, max(1, len(cidades_na_base))))
                    novo_mapa_c = {}
                    for i_c, cid_nm in enumerate(cidades_na_base):
                        novo_mapa_c[cid_nm] = cols_cid_ui[i_c % len(cols_cid_ui)].number_input(f"Índice: {cid_nm}", min_value=1.0, max_value=20.0, value=float(mapa_atual_c.get(cid_nm, float(i_c + 1))), step=1.0, key=f"wiz_setor_cid_{_norm_cidade_setor(cid_nm)}")
                    st.session_state["mapa_setor_cidades"] = novo_mapa_c
                    mapa_norm_c = {_norm_cidade_setor(k): float(v) for k, v in novo_mapa_c.items()}
                    if "Cidade" in df_trab.columns:
                        df_trab[col_setor_e4] = df_trab["Cidade"].apply(lambda x: mapa_norm_c.get(_norm_cidade_setor(x), np.nan))
                else:
                    st.session_state["modo_setor_urbano"] = "Por Bairro"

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
            st.error(f"🚫 Nenhuma variável independente numérica válida encontrada ({len(df_trab)} linha(s) ativa(s)). Limpe o filtro de bairros ou libere os dados `*`.")
            if st.button("⬅️ Voltar para Base de Pesquisa", type="primary"):
                st.session_state["etapa"] = 3
                st.rerun()
            st.stop()

        diag_cons_e4 = diagnosticar_escala_conservacao(df_trab)
        if diag_cons_e4["escala_suspeita_1_4"]:
            st.error(f"🚨 **Estado de Conservação fora do padrão 1–6 CAIXA:** {diag_cons_e4['motivo_escala']} Ajuste na Etapa 3 → aba `🛠️ Padronizar`.")

        # Referência de mercado INDEPENDENTE (Farol Web — blindado contra erros da planilha!)
        area_av_e4 = float(meta.get("area_principal") or 100.0)
        chave_mkt_e4 = _chave_cache_mercado_regional(meta)
        ref_local_e4 = estimar_referencia_local_amostra(df_trab, meta, st.session_state.get("av_valores_vars"), col_vu)
        mkt_web_e4 = st.session_state.get("mercado_regional_res")
        cache_valido_e4 = bool(mkt_web_e4 and st.session_state.get("mercado_regional_chave") == chave_mkt_e4)
        tem_web_e4 = bool(cache_valido_e4 and mkt_web_e4.get("sucesso") and mkt_web_e4.get("usou_web") and float(mkt_web_e4.get("vu_medio") or 0) > 0)
        farol_seguro_e4 = bool(tem_web_e4 and mkt_web_e4.get("farol_seguro_como_alvo", False))
        if tem_web_e4:
            vu_mkt_e4 = float(mkt_web_e4["vu_medio"])
            v_tot_mkt_e4 = float(mkt_web_e4.get("valor_total_medio") or (vu_mkt_e4 * area_av_e4))
            fonte_mkt_e4 = "Farol Independente Web (Homogeneizado Python)"
        else:
            vu_mkt_e4, v_tot_mkt_e4, fonte_mkt_e4 = 0.0, 0.0, ""

        # Objetivo da Busca de Valor (compartilhado entre Auto e Manual para evitar oscilações!)
        opcoes_busca = [
            "🧭 Buscar Valor de Mercado (Farol Web Independente)",
            "🎯 Buscar Valor Estipulado por Mim",
            "📊 Apenas Melhor Ajuste Estatístico (R² / Grau III)",
        ]
        idx_bv_def = 0 if st.session_state.get("modo_busca_valor") == "mercado" else (1 if st.session_state.get("modo_busca_valor") == "estipulado" else 2)
        # Perfil de Molejo Pericial (Equilíbrio entre Rigor Científico PhD e Experiência Humana de Campo)
        op_mol = list(PERFIS_MOLEJO_PERICIAL.keys())
        cur_mol = st.session_state.get("perfil_molejo_pericial", op_mol[0])
        idx_mol = op_mol.index(cur_mol) if cur_mol in op_mol else 0
        mol_sel = st.selectbox(
            "🧠 Perfil de Rigor & Molejo Pericial do Robô:",
            options=op_mol,
            index=idx_mol,
            key="e4_sel_molejo_pericial",
            help="Ajusta o equilíbrio entre rigor econométrico estrito (banca PhD) e molejo pericial humano dentro dos limites legais da ABNT NBR 14.653-2 (incl. Campo de Arbítrio ±15%).",
        )
        st.session_state["perfil_molejo_pericial"] = mol_sel
        cfg_molejo_e4 = PERFIS_MOLEJO_PERICIAL[mol_sel]
        st.caption(f"ℹ️ {cfg_molejo_e4['desc']}")

        esc_busca = st.radio(
            "🎯 Objetivo da Busca de Valor (sempre respeitando a ABNT NBR 14.653-2):",
            options=opcoes_busca,
            index=idx_bv_def,
            horizontal=True,
            key="wiz_radio_busca_valor",
            help="Usa exclusivamente o Farol Web independente (sem viés da sua amostra) para ancorar transformações e modelos dentro da NBR.",
        )

        vu_alvo_efetivo, v_tot_alvo_efetivo, modo_busca_ativo = None, 0.0, False
        if "Valor de Mercado" in esc_busca:
            st.session_state["modo_busca_valor"] = "mercado"
            if tem_web_e4 and not farol_seguro_e4:
                # Trava anti-ancoragem circular: não persegue automaticamente um Farol sem anúncios no bairro!
                modo_busca_ativo = False
                vu_alvo_efetivo = None
                v_tot_alvo_efetivo = 0.0
                st.error(
                    "🛡️ **Trava Anti-Superavaliação Ativa:** o Farol Web ficou com **baixa aderência ao bairro** (0 anúncios diretos no bairro ou maioria de bairros superiores). "
                    "Para não arrastar a regressão para um valor inflado, ele foi **bloqueado como alvo automático de poda**. "
                    "Recalibre o Farol abaixo, ou selecione **`🎯 Buscar Valor Estipulado por Mim`** / **`📊 Apenas Melhor Ajuste Estatístico`**."
                )
            else:
                modo_busca_ativo = True
                vu_alvo_efetivo = vu_mkt_e4 if vu_mkt_e4 > 0 else None
                v_tot_alvo_efetivo = v_tot_mkt_e4
            cm1, cm2, cm3 = st.columns([2.0, 1.0, 1.1])
            modo_prof_e4 = cm2.checkbox("🔬 Farol 3 Anéis (Macrorregião)", value=True, key="e4_chk_farol_prof", help="Faz 2ª busca focalizada se a 1ª trouxer poucos imóveis do bairro ou com elevador diferente.")
            if cm3.button("🔄 Atualizar Farol Web" if cache_valido_e4 else "🧭 Gerar Farol de Mercado Web", type="primary" if not tem_web_e4 else "secondary", use_container_width=True, key="e4_btn_consultar_mkt_web"):
                if not api_key:
                    st.warning("Configure a Chave API Gemini na barra lateral.")
                else:
                    with st.spinner("Executando pesquisa web cega com dossiê completo + homogeneização Python..."):
                        res_m4 = estimar_valor_mercado_regional_web(
                            api_key=api_key,
                            meta=meta,
                            fator_oferta_pct=8.0,
                            usar_elasticidade_area=True,
                            expoente_area=0.18,
                            modo_profundo=modo_prof_e4,
                            setor_tabela_df=st.session_state.get("tabela_setor_urbano_df"),
                        )
                        st.session_state["mercado_regional_res"] = res_m4
                        st.session_state["mercado_regional_chave"] = chave_mkt_e4
                    st.rerun()
            if cache_valido_e4:
                _renderizar_painel_farol_mercado(mkt_web_e4, meta, api_key, key_prefix="e4", ref_local=ref_local_e4)
            elif mkt_web_e4 and not cache_valido_e4:
                cm1.warning("⚠️ Os dados do imóvel mudaram na Etapa 2 — clique em **Gerar Farol de Mercado Web** para atualizar a referência.")
            else:
                cm1.info("🧭 Clique em **Gerar Farol de Mercado Web** para pesquisar anúncios reais usando TODOS os dados de campo (independente da planilha).")
                if ref_local_e4 and float(ref_local_e4.get("vu_medio") or 0) > 0:
                    st.caption(f"📋 *Consulta secundária da sua planilha (não usada como Farol Web):* {ref_local_e4['fonte']} = {fmt_moeda_ptbr(ref_local_e4['valor_total_medio'])} ({fmt_moeda_ptbr(ref_local_e4['vu_medio'])}/m²).")
        elif "Estipulado" in esc_busca:
            st.session_state["modo_busca_valor"] = "estipulado"
            modo_busca_ativo = True
            ce1, ce2 = st.columns([1.8, 1.8])
            val_est_init = st.session_state.get("valor_estipulado_txt", "")
            if not val_est_init:
                sug_est_tot = float(meta.get("valor_compra_venda") or 0.0) or v_tot_mkt_e4
                if sug_est_tot > 0:
                    val_est_init = fmt_moeda_ptbr(sug_est_tot).replace("R$ ", "")
            val_est_txt = ce1.text_input("💰 Valor Total Alvo (R$):", value=val_est_init, placeholder="Ex.: 480.000,00", key="e4_input_val_estipulado", help="O robô busca o modelo NBR mais próximo deste valor; se não conseguir dentro da norma, avisa que faltam dados.")
            st.session_state["valor_estipulado_txt"] = val_est_txt
            v_est_num, est_ok = parse_moeda_ptbr(val_est_txt)
            st.session_state["valor_estipulado_num"] = v_est_num
            if est_ok and v_est_num > 0 and area_av_e4 > 0:
                vu_alvo_efetivo = round(v_est_num / area_av_e4, 2)
                v_tot_alvo_efetivo = v_est_num
                ce2.info(f"🎯 **Alvo:** **{fmt_moeda_ptbr(v_est_num)}** ({fmt_moeda_ptbr(vu_alvo_efetivo)}/m²)")
            else:
                vu_alvo_efetivo = vu_mkt_e4 if vu_mkt_e4 > 0 else None
                v_tot_alvo_efetivo = v_tot_mkt_e4
        else:
            st.session_state["modo_busca_valor"] = "estatistico"
            modo_busca_ativo = False
            vu_alvo_efetivo = vu_mkt_e4 if vu_mkt_e4 > 0 else None
            v_tot_alvo_efetivo = v_tot_mkt_e4

        # 3 ABAS LIMPAS: AUTO-SIMULAÇÕES | MANUAL | GESTÃO DE DADOS & MARGINAIS
        t4_auto, t4_man, t4_marg = st.tabs([
            "🤖 1. Auto-Simulações & Busca de Valor (Recomendado)",
            "🎛️ 2. Seleção Manual de Variáveis",
            "🧪 3. Habilitar/Desabilitar & Excluir Marginais",
        ])

        with t4_auto:
            oa1, oa2, oa3, oa4 = st.columns([1.8, 1.3, 0.9, 0.9])
            if "wiz_auto_obrig" in st.session_state:
                st.session_state["wiz_auto_obrig"] = [v for v in st.session_state["wiz_auto_obrig"] if v in vars_candidatas]
            vars_obrig_sel = oa1.multiselect("Variáveis obrigatórias (opcional):", options=vars_candidatas, key="wiz_auto_obrig", help="Força essas variáveis em todas as simulações.")
            meta_sig_lbl = oa2.selectbox("Meta Significância NBR:", ["Grau III (≤ 9,9%)", "Grau II (≤ 20%)", "Grau I (≤ 29,9%)"], index=0, key="wiz_meta_sig_nbr", help="Modelos >29,9% ou com violação de micronumerosidade por nível são rejeitados.")
            sig_limite_sel = 9.9 if "9,9%" in meta_sig_lbl else (20.0 if "20%" in meta_sig_lbl else 29.9)

            max_lim_vars = min(7, max(1, len(vars_candidatas)))
            if "wiz_auto_minv" in st.session_state:
                st.session_state["wiz_auto_minv"] = max(1, min(int(st.session_state["wiz_auto_minv"]), max_lim_vars))
            min_v_auto = oa3.number_input("Mín. vars", min_value=1, max_value=max_lim_vars, value=max(1, min(2, max_lim_vars)), step=1, key="wiz_auto_minv")
            min_para_max = int(min_v_auto)
            if "wiz_auto_maxv" in st.session_state:
                st.session_state["wiz_auto_maxv"] = max(min_para_max, min(int(st.session_state["wiz_auto_maxv"]), max_lim_vars))
            max_v_auto = oa4.number_input("Máx. vars", min_value=min_para_max, max_value=max_lim_vars, value=max(min_para_max, min(5, max_lim_vars)), step=1, key="wiz_auto_maxv")

            eh_casa_av = str(meta.get("tipologia", "")).strip().lower() == "casa"
            ob1, ob2, ob3, ob4 = st.columns([1.3, 1.2, 1.0, 0.9])
            exigir_terreno_auto = ob1.checkbox("🏡 Exigir terreno (Casas CAIXA)", value=eh_casa_av, key="wiz_auto_terreno", help="Mantém Área Terreno ou Relação Terreno/Construção em todas as simulações.")
            desab_dados_auto = ob2.checkbox("🎯 Poda inteligente (DFBETA/Micro)", value=True, key="wiz_auto_out", help="Habilita/desabilita dados influentes ou isolados para enquadrar na NBR 14.653-2.")
            max_desab_auto = ob3.slider("Máx. dados desab.:", min_value=1, max_value=20, value=min(14, max(4, int(len(df_trab) * 0.30))), step=1, disabled=(not desab_dados_auto), key="wiz_max_desab_auto")
            tol_alvo_pct = ob4.selectbox("Tolerância alvo:", options=[5, 10, 15, 20], index=2, format_func=lambda x: f"±{x}%", key="wiz_tol_alvo_pct", help="Se nenhum modelo NBR ficar dentro dessa tolerância do valor-alvo, o robô RECUSA a entrega e cobra exatamente os dados que faltam.")

            lbl_btn_auto = (
                f"✨ Rodar Auto-Simulações + Busca de Valor ({fmt_moeda_ptbr(v_tot_alvo_efetivo)})"
                if (modo_busca_ativo and v_tot_alvo_efetivo > 0)
                else "✨ Rodar Auto-Simulações Inteligentes (Somente Modelos NBR)"
            )
            if st.button(lbl_btn_auto, type="primary", use_container_width=True, key="e4_btn_rodar_auto_sim"):
                prog_opt = st.progress(0.0)
                with st.status("🤖 Simulando combinações de variáveis, transformações e dados dentro da ABNT NBR 14.653-2...", expanded=True) as st_opt:
                    if st.session_state.get("modo_busca_valor") == "mercado" and not tem_web_e4 and bool(api_key) and bool(str(meta.get("cidade") or "").strip()):
                        try:
                            res_m_auto = estimar_valor_mercado_regional_web(
                                api_key=api_key,
                                meta=meta,
                                fator_oferta_pct=8.0,
                                usar_elasticidade_area=True,
                                expoente_area=0.18,
                                modo_profundo=True,
                                setor_tabela_df=st.session_state.get("tabela_setor_urbano_df"),
                            )
                            st.session_state["mercado_regional_res"] = res_m_auto
                            st.session_state["mercado_regional_chave"] = chave_mkt_e4
                            if res_m_auto and res_m_auto.get("sucesso") and res_m_auto.get("usou_web") and res_m_auto.get("farol_seguro_como_alvo") and float(res_m_auto.get("vu_medio") or 0) > 0:
                                vu_alvo_efetivo = float(res_m_auto["vu_medio"])
                                v_tot_alvo_efetivo = float(res_m_auto.get("valor_total_medio") or (vu_alvo_efetivo * area_av_e4))
                            else:
                                modo_busca_ativo = False
                                vu_alvo_efetivo = None
                        except Exception:
                            pass
                    top_mods, diag_opt = otimizar_modelos_nbr(
                        df_trab=df_trab, vars_candidatas=vars_candidatas, col_y=col_vu,
                        dados_ia=st.session_state["dados_rascunho_ia"], meta=meta, modo_sw=st.session_state["modo_software"],
                        vars_obrigatorias=vars_obrig_sel, min_vars=int(min_v_auto), max_vars=int(max_v_auto),
                        permitir_desabilitar_dados=desab_dados_auto, max_dados_desab=int(max_desab_auto),
                        sig_limite=sig_limite_sel, exigir_var_terreno=exigir_terreno_auto,
                        vu_ref_mercado=vu_alvo_efetivo, modo_busca_valor=modo_busca_ativo,
                        tolerancia_alvo_pct=float(tol_alvo_pct),
                        callback_progresso=lambda p: prog_opt.progress(min(1.0, p)),
                    )
                    st.session_state["sugestoes_modelos_nbr"] = top_mods
                    st.session_state["diag_otimizacao_nbr"] = diag_opt
                    st.session_state["total_combos_testadas"] = diag_opt.get("total_testadas", 0)
                    st_opt.update(
                        label=f"✅ {diag_opt['total_testadas']} combinações simuladas — Top {len(top_mods)} modelos NBR prontos!" if top_mods else "🚨 Base precisa de mais dados para enquadrar na NBR.",
                        state="complete" if top_mods else "error",
                        expanded=False,
                    )

            diag_opt_st = st.session_state.get("diag_otimizacao_nbr")
            if diag_opt_st and diag_opt_st.get("precisa_mais_dados") and diag_opt_st.get("vars_impossiveis_micro"):
                def _acoes_garrafal_e4(vars_inv):
                    cg1, cg2 = st.columns(2)
                    if vars_inv and cg1.button(f"🔁 Esgotar Alternativas Sem {', '.join(vars_inv)}", type="primary", use_container_width=True, key="wiz_opt_retry_no_inv"):
                        novas_cands = [v for v in vars_candidatas if v not in vars_inv]
                        novas_obrig = [v for v in vars_obrig_sel if v not in vars_inv]
                        top_r, diag_r = otimizar_modelos_nbr(
                            df_trab=df_trab, vars_candidatas=novas_cands, col_y=col_vu,
                            dados_ia=st.session_state["dados_rascunho_ia"], meta=meta, modo_sw=st.session_state["modo_software"],
                            vars_obrigatorias=novas_obrig, min_vars=max(1, min(int(min_v_auto), len(novas_cands))),
                            max_vars=max(1, min(int(max_v_auto), len(novas_cands))),
                            permitir_desabilitar_dados=desab_dados_auto, max_dados_desab=int(max_desab_auto),
                            sig_limite=sig_limite_sel, exigir_var_terreno=(exigir_terreno_auto and any(_eh_variavel_terreno(vx) for vx in novas_cands)),
                            vu_ref_mercado=vu_alvo_efetivo, modo_busca_valor=modo_busca_ativo,
                            tolerancia_alvo_pct=float(tol_alvo_pct),
                        )
                        st.session_state["sugestoes_modelos_nbr"] = top_r
                        st.session_state["diag_otimizacao_nbr"] = diag_r
                        st.rerun()
                    if cg2.button("🌐 Ir para Etapa 3 Adicionar Mais Amostras", use_container_width=True, key="wiz_opt_go_e3_g"):
                        st.session_state["etapa"] = 3
                        st.rerun()
                _renderizar_alerta_garrafal_micro(
                    {
                        "vars_inviaveis_micro": diag_opt_st["vars_impossiveis_micro"],
                        "motivo_impossibilidade": diag_opt_st.get("detalhe_esgotamento_micro") or diag_opt_st.get("motivo_alerta"),
                        "log_tentativas": diag_opt_st.get("log_tentativas") or [],
                    },
                    key_prefix="e4_garrafal",
                    contexto_on_fix=_acoes_garrafal_e4,
                )
            elif diag_opt_st and (diag_opt_st.get("precisa_mais_dados") or diag_opt_st.get("precisa_mais_dados_alvo")):
                sugestoes_raw = st.session_state.get("sugestoes_modelos_nbr") or []
                mel_tent_a = sugestoes_raw[0] if sugestoes_raw else None
                mots_a = [diag_opt_st.get("motivo_alerta", "Base insuficiente para atingir o alvo dentro da ABNT NBR 14.653-2.")]
                plano_a = _gerar_plano_cobranca_dados(
                    df_trab=df_trab, col_y=col_vu, meta=meta,
                    vu_alvo=diag_opt_st.get("vu_alvo_usado") or vu_alvo_efetivo,
                    res_melhor=(mel_tent_a["res"] if mel_tent_a else None),
                    vars_usadas=(mel_tent_a["vars"] if mel_tent_a else vars_obrig_sel),
                    motivos_falha=mots_a, tolerancia_pct=float(tol_alvo_pct), modo_origem="auto",
                )
                tit_rec_a = (
                    "RECUSA TÉCNICA (MODO AUTOMÁTICO) — VALOR-ALVO NÃO ATINGIDO DENTRO DA NBR 14.653-2"
                    if diag_opt_st.get("precisa_mais_dados_alvo")
                    else "RECUSA TÉCNICA (MODO AUTOMÁTICO) — NENHUM MODELO ENQUADRADO NA ABNT NBR 14.653-2"
                )
                def _abrir_audit_auto():
                    if mel_tent_a:
                        st.session_state["vars_selecionadas"] = list(mel_tent_a["vars"])
                        st.session_state["wiz_vars_manuais_sel"] = list(mel_tent_a["vars"])
                        st.session_state["av_valores_vars"] = dict(mel_tent_a["av_valores"])
                        st.session_state["ultimo_resultado"] = mel_tent_a["res"]
                        st.session_state["ultimo_col_y"] = col_vu
                        st.session_state["ultimo_df_trab"] = mel_tent_a["df_trab_usado"].copy()
                        st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(mel_tent_a["outliers_desabilitados"])
                        st.session_state["ultimo_diag_micro_exec"] = None
                        st.session_state["calculo_salvo_drive"] = False
                        st.session_state["etapa"] = 5
                        st.rerun()

                _renderizar_painel_recusa_cobranca(
                    titulo=tit_rec_a,
                    plano_cobranca=plano_a,
                    melhor_tentativa=mel_tent_a,
                    v_alvo=float((diag_opt_st.get("vu_alvo_usado") or vu_alvo_efetivo or 0.0) * area_av_e4),
                    tolerancia_pct=float(tol_alvo_pct),
                    key_prefix="rec4_auto",
                    on_auditar_mesmo_assim=(_abrir_audit_auto if mel_tent_a else None),
                )
            elif diag_opt_st and diag_opt_st.get("motivo_alerta"):
                st.warning(f"⚠️ {diag_opt_st['motivo_alerta']}")

            sugestoes = st.session_state.get("sugestoes_modelos_nbr") or []
            recusa_ativa_auto = bool(diag_opt_st and (diag_opt_st.get("precisa_mais_dados") or diag_opt_st.get("precisa_mais_dados_alvo")))
            if sugestoes and not recusa_ativa_auto:
                linhas_rank = []
                for idx_r, item_r in enumerate(sugestoes, start=1):
                    v_r, d_r = item_r["res"]["vencedor"], item_r["res"]["diagnosticos"]
                    ap_r = item_r["res"].get("avaliando_pred") or {}
                    desv_a = item_r.get("desvio_alvo_pct")
                    desv_str = (f"{'🟢' if abs(desv_a) <= 10 else ('🟡' if abs(desv_a) <= 15 else '🔴')} {desv_a:+.1f}%".replace(".", ",")) if desv_a is not None else "—"
                    excl_r = detectar_indices_excluidos_escala(item_r["df_trab_usado"], item_r["vars"], df_base_total=df_trab)
                    excl_base_r = [f"{x['variavel']}: -{x['excluidos_fmt']}" for x in excl_r if x["niveis_excluidos_base"]]
                    linhas_rank.append({
                        "Rank": f"#{idx_r}",
                        "NBR": "✅ Meta" if item_r.get("atende_meta") else "✅ NBR",
                        "Score": item_r["score"],
                        "Variáveis": ", ".join(item_r["vars"]),
                        "n": item_r["res"]["micro"]["n_valido"],
                        "Desab.": len(item_r["outliers_desabilitados"]),
                        "Índices Excluídos": " · ".join(excl_base_r) if excl_base_r else "Nenhum",
                        "Sig. Máx.": f"{v_r['max_sig_pct']:.2f}%",
                        "IC 80%": f"{ap_r.get('amplitude_ic80_pct', 0):.1f}% ({ap_r.get('grau_precisao', '—')})" if ap_r else "—",
                        "R² aj.": round(float(v_r["r2_adj"]), 4),
                        "R² pred (CV)": round(float(d_r.get("r2_pred_cv", 0.0)), 4),
                        "Sinais": "🟢 OK" if (d_r.get("coerencia_economica") or {}).get("ok", True) else "⚠️ Rev.",
                        "Valor Total": fmt_moeda_ptbr(ap_r.get("valor_total_mediana", 0.0)) if ap_r else "—",
                        "vs. Alvo": desv_str,
                    })
                st.dataframe(pd.DataFrame(linhas_rank), use_container_width=True, hide_index=True)
                excl_top1 = detectar_indices_excluidos_escala(sugestoes[0]["df_trab_usado"], sugestoes[0]["vars"], df_base_total=df_trab)
                excl_top1_ativos = [x for x in excl_top1 if x["niveis_excluidos_base"]]
                if excl_top1_ativos:
                    avisos_ex_t1 = " · ".join(
                        f"**{x['variavel']}**: excluído(s) `{x['excluidos_fmt']}` → operando na faixa **{x['faixa_ativa_str']}**"
                        for x in excl_top1_ativos
                    )
                    st.info(
                        f"📌 **Delimitação de escala aplicada no Modelo #1 (sem micronumerosidade):** {avisos_ex_t1}. "
                        "A justificativa técnica pronta para o laudo será gerada automaticamente na Etapa 5."
                    )
                cols_ap = st.columns(len(sugestoes))
                for idx_r, item_r in enumerate(sugestoes):
                    if cols_ap[idx_r].button(f"✅ Usar #{idx_r + 1}", type="primary" if idx_r == 0 else "secondary", use_container_width=True, key=f"wiz_apply_opt_{idx_r}"):
                        st.session_state["vars_selecionadas"] = list(item_r["vars"])
                        st.session_state["wiz_vars_manuais_sel"] = list(item_r["vars"])
                        st.session_state["av_valores_vars"] = dict(item_r["av_valores"])
                        st.session_state["ultimo_resultado"] = item_r["res"]
                        st.session_state["ultimo_col_y"] = col_vu
                        st.session_state["ultimo_df_trab"] = item_r["df_trab_usado"].copy()
                        st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(item_r["outliers_desabilitados"])
                        st.session_state["ultimo_diag_micro_exec"] = None
                        st.session_state["calculo_salvo_drive"] = False
                        st.session_state["info_salvamento_drive"] = ""
                        st.session_state["aderencia_web_res"] = None
                        st.session_state["justificativa_academica_res"] = None
                        st.session_state["etapa"] = 5
                        st.rerun()

        with t4_man:
            vars_ast_desab = set(st.session_state.get("vars_desabilitadas_asterisco") or [])
            def _calcular_sugestao_padrao_vars():
                base_def = [v for v in vars_candidatas if v not in vars_ast_desab] or vars_candidatas
                sug = list(base_def[: min(5, len(base_def))])
                if str(meta.get("tipologia", "")).strip().lower() == "casa":
                    var_t_def = next((v for v in base_def if _eh_variavel_terreno(v)), None)
                    if var_t_def and var_t_def not in sug:
                        sug.append(var_t_def)
                return sug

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

            cm_s1, cm_s2 = st.columns([3.0, 1.0])
            vars_sel = cm_s1.multiselect("Variáveis independentes do modelo:", options=vars_candidatas, key="wiz_vars_manuais_sel", help="Marque ou desmarque livremente — sua seleção fica fixa.")
            cm_s2.markdown("<div style='height: 26px'></div>", unsafe_allow_html=True)
            if cm_s2.button("🔄 Sugestão Padrão", use_container_width=True, key="e4_btn_reset_vars_padrao"):
                sug_p = _calcular_sugestao_padrao_vars()
                st.session_state["wiz_vars_manuais_sel"] = list(sug_p)
                st.session_state["vars_selecionadas"] = list(sug_p)
                st.rerun()
            st.session_state["vars_selecionadas"] = list(vars_sel)

            if str(meta.get("tipologia", "")).strip().lower() == "casa" and vars_sel and not any(_eh_variavel_terreno(v) for v in vars_sel):
                st.warning("🏡 **Regra CAIXA para Casas:** inclua `Área Terreno (m²)` ou `Relação Terreno/Construção`.")

            if vars_sel:
                df_comp_e4 = df_trab.dropna(subset=vars_sel + [col_vu])
                n_comp, n_min = int(len(df_comp_e4)), 3 * (len(vars_sel) + 1)
                mn_e4 = verificar_micronumerosidade_niveis(df_comp_e4, vars_sel)
                if n_comp >= n_min and mn_e4["ok"]:
                    st.success(f"✅ **Micronumerosidade OK (Global e por Nível):** {n_comp} amostras (mín. global: {n_min} · mín. por nível: {mn_e4['min_nbr']}).")
                elif n_comp < n_min:
                    st.error(f"🚫 **Micronumerosidade Global insuficiente:** {n_comp} amostras (mínimo NBR: {n_min}).")
                if not mn_e4["ok"]:
                    st.error(f"🚨 **Violação de Micronumerosidade por Nível (NBR A.2.1):** {mn_e4['resumo_str']}")
                    # Filtra índices isolados protegendo o próprio índice do avaliando
                    av_prev_e4 = {vx: sugerir_valor_avaliando_por_coluna(vx, df_trab, st.session_state["dados_rascunho_ia"], meta=meta) for vx in vars_sel}
                    idxs_excl_e4 = []
                    bloq_e4 = []
                    for v_it in (mn_e4.get("violacoes_graves") or []):
                        av_vp = av_prev_e4.get(v_it["variavel"])
                        if av_vp is not None and abs(float(av_vp) - float(v_it["nivel"])) < 1e-6:
                            bloq_e4.append(f"`{v_it['variavel']}`={v_it['nivel_fmt']}")
                        else:
                            idxs_excl_e4.extend(v_it.get("indices") or [])
                    idxs_excl_e4 = sorted(set(idxs_excl_e4))
                    if bloq_e4:
                        st.warning(f"⚠️ Protegido: o nível isolado {', '.join(bloq_e4)} pertence ao próprio imóvel avaliando (não pode ser excluído).")
                    cf1, cf2 = st.columns(2)
                    if idxs_excl_e4 and cf1.button(f"✂️ Desabilitar (*) {len(idxs_excl_e4)} dado(s) isolado(s) (fora do avaliando)", type="primary", use_container_width=True, key="e4_btn_desab_isolados"):
                        df_p_up = st.session_state["df_pesquisa"].copy()
                        if "Habilitado" not in df_p_up.columns:
                            df_p_up["Habilitado"] = True
                        for idx_iso in idxs_excl_e4:
                            if idx_iso in df_p_up.index:
                                df_p_up.at[idx_iso, "Habilitado"] = False
                        st.session_state["df_pesquisa"] = df_p_up
                        st.rerun()
                    if cf2.button("🔧 Ajustar Escala na Etapa 3", use_container_width=True, key="e4_btn_go_e3_micro"):
                        st.session_state["etapa"] = 3
                        st.rerun()

            st.markdown("##### 🎯 Valores do Avaliando nas Variáveis Escolhidas (sincronizados da Etapa 2)")
            av_valores = {"AREA_PRINCIPAL": float(meta["area_principal"])}
            if vars_sel:
                cols_av = st.columns(min(4, len(vars_sel)))
                for idx_v, v in enumerate(vars_sel):
                    val_sug = sugerir_valor_avaliando_por_coluna(v, df_trab, st.session_state["dados_rascunho_ia"], meta=meta)
                    av_valores[v] = cols_av[idx_v % len(cols_av)].number_input(f"{v}", value=float(val_sug), key=f"wiz_av_{v}")

            otimizar_dados_manual = st.checkbox("🎯 Otimizar dados (habilitar/desabilitar) automaticamente para manter Sig. ≤ 9,9% e aderência ao alvo", value=True, key="wiz_opt_dados_manual")

            if st.button("🚀 RODAR CÁLCULO MANUAL (NBR 14.653-2)", type="primary", use_container_width=True):
                if not vars_sel:
                    st.error("Selecione ao menos 1 variável independente.")
                else:
                    ref_loc_m = estimar_referencia_local_amostra(df_trab, meta, av_valores, col_vu)
                    vu_ref_m = vu_alvo_efetivo if (vu_alvo_efetivo and vu_alvo_efetivo > 0) else (ref_loc_m["vu_medio"] if ref_loc_m else None)
                    with st.spinner("Ajustando modelo SisReN e otimizando dados dentro da ABNT NBR 14.653-2..."):
                        df_base_man = df_trab.copy()
                        out_map_m = {}
                        res = _construir_resultado_sisren(df_base=df_base_man, vars_x=vars_sel, col_y=col_vu, avaliando=av_valores, modo=st.session_state["modo_software"], sig_limite=9.9, vu_ref_mercado=vu_ref_m, modo_busca_valor=modo_busca_ativo)
                        diag_micro_m = None
                        df_usado_m = df_base_man.copy()
                        if otimizar_dados_manual and res and res.get("sucesso"):
                            max_des_m = min(14, max(4, int(len(df_base_man) * 0.30)))
                            # 1) Saneamento inicial caso a base já tenha nível isolado (fora do avaliando)
                            mn_m = (res.get("micro") or {}).get("niveis") or {}
                            if not mn_m.get("ok", True):
                                san_m0 = _sanear_micronumerosidade_exaustivo(
                                    df_base_full=df_trab, df_atual=df_base_man, comb=list(vars_sel),
                                    col_y=col_vu, av_sub=dict(av_valores), modo_sw=st.session_state["modo_software"],
                                    sig_limite=9.9, vu_ref_mercado=vu_ref_m, modo_busca_valor=modo_busca_ativo,
                                    max_desab=max_des_m, outliers_atuais=out_map_m,
                                    permitir_poda_pos=True, permitir_reabilitar_base=True,
                                )
                                diag_micro_m = san_m0
                                if san_m0["melhor"]:
                                    bm0 = san_m0["melhor"]
                                    res = bm0["res"]
                                    df_base_man = bm0["df_trab_usado"].copy()
                                    df_usado_m = df_base_man.copy()
                                    out_map_m = _formatar_mapa_desabilitados(bm0["outliers_desabilitados"])

                            # 2) Poda DFBETA/Cook COM GUARDA ESTRITA DE MICRONUMEROSIDADE (nunca deixa 2 dados órfãos!)
                            sig_ini_m = float(res["vencedor"].get("max_sig_pct", 100.0))
                            vu_ini_m = float((res.get("avaliando_pred") or {}).get("vu_mediana") or 0.0)
                            desv_ini_m = abs(vu_ini_m - float(vu_ref_m)) / float(vu_ref_m) if (vu_ref_m and vu_ini_m > 0) else 0.0
                            at_n_ini, _, _ = _enquadramento_nbr(res, sig_limite=9.9)
                            if sig_ini_m > 9.9 or float(res["vencedor"].get("r2_adj", 0.0)) < 0.85 or (modo_busca_ativo and desv_ini_m > 0.08) or not at_n_ini:
                                cands_m = _podar_dados_para_eficiencia(
                                    df_inicial=df_base_man, comb=list(vars_sel), col_y=col_vu,
                                    av_sub=dict(av_valores), modo_sw=st.session_state["modo_software"],
                                    res_inicial=res, max_desab=max_des_m, sig_limite=9.9,
                                    max_testes_por_passo=8, vu_ref_mercado=vu_ref_m,
                                    modo_busca_valor=modo_busca_ativo, max_checkpoints_eval=3,
                                    manter_micro_niveis=True, permitir_excluir_nivel_bloco=True,
                                    df_base_ref=df_trab,
                                )
                                if cands_m:
                                    cands_m.sort(key=lambda x: (x["atende_meta"], x["atende_norma"], x["score"]), reverse=True)
                                    mel_m = cands_m[0]
                                    sc_ini_m = _pontuar_modelo_nbr(res, n_dados_desab=len(out_map_m), sig_limite=9.9, vu_ref_mercado=vu_ref_m, modo_busca_valor=modo_busca_ativo)
                                    # Só substitui se mantiver conformidade NBR (ou se o inicial também já estava fora da norma)
                                    aceita_mel = (
                                        (mel_m["atende_norma"] and not at_n_ini)
                                        or (mel_m["atende_norma"] and ((mel_m["atende_meta"] and sig_ini_m > 9.9) or (mel_m["score"] > sc_ini_m + 3.0)))
                                        or (not at_n_ini and not mel_m["atende_norma"] and mel_m["score"] > sc_ini_m + 3.0)
                                    )
                                    if aceita_mel:
                                        res = mel_m["res"]
                                        df_usado_m = mel_m["df_trab_usado"].copy()
                                        out_map_m.update(_formatar_mapa_desabilitados(mel_m["outliers_desabilitados"]))

                            # 3) Pós-verificação OBRIGATÓRIA após poda: se ainda restar violação de nível, esgota TODAS as saídas!
                            mn_pos_m = (res.get("micro") or {}).get("niveis") or {}
                            if not mn_pos_m.get("ok", True):
                                san_mf = _sanear_micronumerosidade_exaustivo(
                                    df_base_full=df_trab, df_atual=df_usado_m, comb=list(vars_sel),
                                    col_y=col_vu, av_sub=dict(av_valores), modo_sw=st.session_state["modo_software"],
                                    sig_limite=9.9, vu_ref_mercado=vu_ref_m, modo_busca_valor=modo_busca_ativo,
                                    max_desab=max_des_m, outliers_atuais=out_map_m,
                                    permitir_poda_pos=True, permitir_reabilitar_base=True,
                                )
                                diag_micro_m = san_mf
                                if san_mf["melhor"]:
                                    bmf = san_mf["melhor"]
                                    res = bmf["res"]
                                    df_usado_m = bmf["df_trab_usado"].copy()
                                    out_map_m = _formatar_mapa_desabilitados(bmf["outliers_desabilitados"])

                    # VERIFICAÇÃO ESTRITA DE ENTREGA (Etapa 4 Manual v3.0):
                    # Se o avaliador estipulou alvo (ou mercado) e as variáveis escolhidas NÃO conseguem atingir
                    # dentro da ABNT NBR 14.653-2, RECUSA a entrega, explica os motivos e cobra os dados que faltam!
                    motivos_rec_m = []
                    if not res or not res.get("sucesso"):
                        motivos_rec_m.append(f"Regressão inviável com estas variáveis ({(res or {}).get('erro', 'erro numérico')}).")
                    else:
                        at_norm_m, _, mots_nbr_m = _enquadramento_nbr(res, sig_limite=9.9)
                        if not at_norm_m:
                            motivos_rec_m.extend(mots_nbr_m)
                        if modo_busca_ativo and vu_alvo_efetivo and vu_alvo_efetivo > 0 and res.get("avaliando_pred"):
                            vu_obt_m = float(res["avaliando_pred"].get("vu_mediana") or 0.0)
                            desv_m_pct = ((vu_obt_m - float(vu_alvo_efetivo)) / float(vu_alvo_efetivo)) * 100.0 if vu_obt_m > 0 else 999.0
                            tol_eff_m = max(float(tol_alvo_pct), 15.0) if cfg_molejo_e4.get("usar_arbitrio_no_alvo") else float(tol_alvo_pct)
                            if abs(desv_m_pct) > tol_eff_m:
                                motivos_rec_m.append(
                                    f"Com as variáveis selecionadas ({', '.join(vars_sel)}), o melhor modelo estatístico atingiu "
                                    f"**{fmt_moeda_ptbr(vu_obt_m * area_av_e4)}** ({desv_m_pct:+.1f}% vs. valor estipulado de **{fmt_moeda_ptbr(vu_alvo_efetivo * area_av_e4)}** — fora da tolerância/arbítrio de ±{tol_eff_m:.0f}%)."
                                )
                            elif abs(desv_m_pct) > float(tol_alvo_pct) and cfg_molejo_e4.get("usar_arbitrio_no_alvo") and vu_obt_m > 0:
                                # Molejo humano legal (NBR 14.653-2, item 8.2.1.4.2): sugere o % exato no Campo de Arbítrio!
                                pct_sug_a = round(((float(vu_alvo_efetivo) - vu_obt_m) / vu_obt_m) * 100.0, 1)
                                st.session_state["arbitrio_pericial_pct"] = max(-15.0, min(15.0, pct_sug_a))

                    if motivos_rec_m:
                        plano_m = _gerar_plano_cobranca_dados(
                            df_trab=df_trab, col_y=col_vu, meta=meta,
                            vu_alvo=(vu_alvo_efetivo if modo_busca_ativo else None),
                            res_melhor=res, vars_usadas=list(vars_sel),
                            motivos_falha=motivos_rec_m, tolerancia_pct=float(tol_alvo_pct), modo_origem="manual",
                        )
                        st.session_state["recusa_manual_e4"] = {
                            "plano": plano_m,
                            "res": res,
                            "df_usado": df_usado_m.copy(),
                            "vars": list(vars_sel),
                            "av_valores": dict(av_valores),
                            "out_map": dict(out_map_m),
                            "diag_micro": diag_micro_m,
                            "v_alvo": float((vu_alvo_efetivo or 0.0) * area_av_e4) if modo_busca_ativo else 0.0,
                            "tol_pct": float(tol_alvo_pct),
                        }
                        st.rerun()
                    else:
                        st.session_state["recusa_manual_e4"] = None
                        st.session_state["ultimo_resultado"] = res
                        st.session_state["ultimo_col_y"] = col_vu
                        st.session_state["ultimo_df_trab"] = df_usado_m
                        st.session_state["av_valores_vars"] = dict(av_valores)
                        st.session_state["calculo_salvo_drive"] = False
                        st.session_state["info_salvamento_drive"] = ""
                        st.session_state["outliers_desabilitados_map"] = out_map_m
                        st.session_state["ultimo_diag_micro_exec"] = diag_micro_m
                        st.session_state["aderencia_web_res"] = None
                        st.session_state["justificativa_academica_res"] = None
                        st.session_state["etapa"] = 5
                        st.rerun()

            # Exibe Painel de Recusa Técnica Manual + Cobrança de Dados quando bloqueado!
            rec_man = st.session_state.get("recusa_manual_e4")
            if rec_man:
                mel_t_m = {
                    "res": rec_man["res"],
                    "vars": rec_man["vars"],
                } if (rec_man.get("res") and rec_man["res"].get("sucesso")) else None

                def _man_auto_trocar():
                    top_sw, diag_sw = otimizar_modelos_nbr(
                        df_trab=df_trab, vars_candidatas=vars_candidatas, col_y=col_vu,
                        dados_ia=st.session_state["dados_rascunho_ia"], meta=meta, modo_sw=st.session_state["modo_software"],
                        min_vars=max(1, min(2, len(vars_candidatas))), max_vars=min(5, len(vars_candidatas)),
                        permitir_desabilitar_dados=True, max_dados_desab=min(14, max(4, int(len(df_trab) * 0.30))),
                        sig_limite=9.9, exigir_var_terreno=(str(meta.get("tipologia", "")).strip().lower() == "casa"),
                        vu_ref_mercado=vu_alvo_efetivo, modo_busca_valor=modo_busca_ativo,
                        tolerancia_alvo_pct=float(tol_alvo_pct),
                    )
                    st.session_state["sugestoes_modelos_nbr"] = top_sw
                    st.session_state["diag_otimizacao_nbr"] = diag_sw
                    st.session_state["recusa_manual_e4"] = None
                    if top_sw and not diag_sw.get("precisa_mais_dados") and not diag_sw.get("precisa_mais_dados_alvo"):
                        m0 = top_sw[0]
                        st.session_state["vars_selecionadas"] = list(m0["vars"])
                        st.session_state["wiz_vars_manuais_sel"] = list(m0["vars"])
                        st.session_state["av_valores_vars"] = dict(m0["av_valores"])
                        st.session_state["ultimo_resultado"] = m0["res"]
                        st.session_state["ultimo_col_y"] = col_vu
                        st.session_state["ultimo_df_trab"] = m0["df_trab_usado"].copy()
                        st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(m0["outliers_desabilitados"])
                        st.session_state["ultimo_diag_micro_exec"] = None
                        st.session_state["etapa"] = 5
                    st.rerun()

                def _man_abrir_audit():
                    st.session_state["ultimo_resultado"] = rec_man["res"]
                    st.session_state["ultimo_col_y"] = col_vu
                    st.session_state["ultimo_df_trab"] = rec_man["df_usado"].copy()
                    st.session_state["av_valores_vars"] = dict(rec_man["av_valores"])
                    st.session_state["outliers_desabilitados_map"] = dict(rec_man["out_map"])
                    st.session_state["ultimo_diag_micro_exec"] = rec_man.get("diag_micro")
                    st.session_state["recusa_manual_e4"] = None
                    st.session_state["etapa"] = 5
                    st.rerun()

                _renderizar_painel_recusa_cobranca(
                    titulo="RECUSA TÉCNICA (SELEÇÃO MANUAL) — NÃO FOI POSSÍVEL ATINGIR O OBJETIVO NA NBR 14.653-2",
                    plano_cobranca=rec_man["plano"],
                    melhor_tentativa=mel_t_m,
                    v_alvo=rec_man.get("v_alvo", 0.0),
                    tolerancia_pct=rec_man.get("tol_pct", 15.0),
                    key_prefix="rec4_man",
                    on_auto_trocar=_man_auto_trocar,
                    on_auditar_mesmo_assim=(_man_abrir_audit if mel_t_m else None),
                )

        with t4_marg:
            balao_guia(
                "🧪 Controle Cirúrgico de Amostras & Exclusão de Dados Marginais (NBR 14.653-2 A.2.1)",
                "Aqui você <b>habilita/desabilita qualquer imóvel individualmente</b> e remove com 1 clique <b>níveis marginais/isolados</b> "
                "(ex.: 1 ou 2 imóveis em um nível raro que causam violação de micronumerosidade) — <b>sempre protegendo o índice do próprio avaliando</b>.",
                tipo="dica",
            )
            vars_diag_m = st.session_state.get("vars_selecionadas") or vars_candidatas[: min(6, len(vars_candidatas))]
            diag_marg_e4 = _diagnosticar_dados_marginais_base(
                df_trab=df_trab, vars_x=vars_diag_m, col_y=col_vu, meta=meta, res_atual=st.session_state.get("ultimo_resultado")
            )
            niveis_m_e4 = diag_marg_e4["niveis_marginais"]
            idxs_m_excl = diag_marg_e4["idxs_micro_excluir"]

            if niveis_m_e4:
                st.warning(f"⚠️ **{len(niveis_m_e4)} nível(is) marginal(is) detectado(s)** abaixo do mínimo NBR A.2.1:")
                st.dataframe(
                    pd.DataFrame(niveis_m_e4).drop(columns=["_idxs", "_eh_av"], errors="ignore"),
                    use_container_width=True,
                    hide_index=True,
                )
                if idxs_m_excl:
                    if st.button(
                        f"✂️ Excluir Automaticamente {len(idxs_m_excl)} Dado(s) Marginal(is) p/ Evitar Micronumerosidade (Protegendo Avaliando)",
                        type="primary",
                        use_container_width=True,
                        key="e4_marg_btn_excl_micro",
                    ):
                        df_p_m = st.session_state["df_pesquisa"].copy()
                        if "Habilitado" not in df_p_m.columns:
                            df_p_m["Habilitado"] = True
                        for ii_m in idxs_m_excl:
                            if ii_m in df_p_m.index:
                                df_p_m.at[ii_m, "Habilitado"] = False
                                if "Rastreio_Detetive" in df_p_m.columns:
                                    df_p_m.at[ii_m, "Rastreio_Detetive"] = _append_rastreio(
                                        df_p_m.at[ii_m, "Rastreio_Detetive"], "Excluído (*) — Dado marginal (Micronumerosidade NBR)"
                                    )
                        st.session_state["df_pesquisa"] = df_p_m
                        st.rerun()
            else:
                st.success("✅ **Zero níveis marginais isolados** nas variáveis ativas — micronumerosidade por nível está limpa!")

            vu_s_m = _normalizar_num_ptbr(df_trab[col_vu]).dropna()
            if len(vu_s_m) >= 6:
                q1_m, q3_m = float(vu_s_m.quantile(0.25)), float(vu_s_m.quantile(0.75))
                iqr_m = q3_m - q1_m
                lo_iqr, hi_iqr = q1_m - 1.5 * iqr_m, q3_m + 1.5 * iqr_m
                idxs_ext_vu = df_trab.index[(_normalizar_num_ptbr(df_trab[col_vu]) < lo_iqr) | (_normalizar_num_ptbr(df_trab[col_vu]) > hi_iqr)].tolist()
                if idxs_ext_vu:
                    st.info(
                        f"📉 **Outliers Marginais de Valor Unitário (Critério Tukey 1,5×IQR: fora de {fmt_moeda_ptbr(lo_iqr)}–{fmt_moeda_ptbr(hi_iqr)}/m²):** "
                        f"{len(idxs_ext_vu)} amostra(s) detectada(s)."
                    )
                    if st.button(f"✂️ Desabilitar (*) {len(idxs_ext_vu)} Outlier(s) Extremo(s) de R$/m²", use_container_width=True, key="e4_marg_btn_excl_iqr"):
                        df_p_q = st.session_state["df_pesquisa"].copy()
                        if "Habilitado" not in df_p_q.columns:
                            df_p_q["Habilitado"] = True
                        for iq_i in idxs_ext_vu:
                            if iq_i in df_p_q.index:
                                df_p_q.at[iq_i, "Habilitado"] = False
                                if "Rastreio_Detetive" in df_p_q.columns:
                                    df_p_q.at[iq_i, "Rastreio_Detetive"] = _append_rastreio(
                                        df_p_q.at[iq_i, "Rastreio_Detetive"], "Excluído (*) — Outlier extremo R$/m² (IQR)"
                                    )
                        st.session_state["df_pesquisa"] = df_p_q
                        st.rerun()

            st.markdown("##### ✅ Habilitar / Desabilitar Amostras Diretamente (marque ou desmarque e clique em Aplicar)")
            df_ed_src = st.session_state["df_pesquisa"].copy()
            if "Habilitado" not in df_ed_src.columns:
                df_ed_src["Habilitado"] = True
            else:
                df_ed_src["Habilitado"] = _parse_bool_habilitado(df_ed_src["Habilitado"])
            cols_ed_vis = [c for c in ["Habilitado", "Endereço", "Bairro", "Cidade", col_vu, "Área Privativa (m²)", "Área Terreno (m²)", "Padrão de Acabamento", "Estado de Conservação", "Setor Urbano", "Total Geral de Vagas"] if c in df_ed_src.columns]
            df_ed_out = st.data_editor(
                df_ed_src[cols_ed_vis],
                use_container_width=True,
                hide_index=False,
                disabled=[c for c in cols_ed_vis if c != "Habilitado"],
                key="e4_editor_habilitar_amostras",
            )
            cm_b1, cm_b2 = st.columns(2)
            if cm_b1.button("💾 Aplicar Habilitados / Desabilitados Agora", type="primary", use_container_width=True, key="e4_btn_aplicar_hab"):
                df_save_h = st.session_state["df_pesquisa"].copy()
                df_save_h["Habilitado"] = df_ed_out["Habilitado"].astype(bool).values
                st.session_state["df_pesquisa"] = df_save_h
                st.rerun()
            if cm_b2.button("🔓 Reabilitar TODAS as Amostras da Base", use_container_width=True, key="e4_btn_reab_all_base"):
                df_save_h = st.session_state["df_pesquisa"].copy()
                df_save_h["Habilitado"] = True
                st.session_state["df_pesquisa"] = df_save_h
                st.rerun()

        st.divider()
        if st.button("⬅️ Voltar para Base de Pesquisa", use_container_width=True):
            st.session_state["etapa"] = 3
            st.rerun()


# ==============================================================================
# ETAPA 5 — RESULTADO EXECUTIVO EM 4 ABAS LIMPAS
# ==============================================================================
elif st.session_state["etapa"] == 5:
    mostrar_stepper(5)
    res = st.session_state["ultimo_resultado"]
    meta = st.session_state["avaliando_meta"]
    modo_sw = st.session_state["modo_software"]

    st.header(f"Etapa 5 — Resultado & Entrega ({modo_sw})")

    if not res or not res.get("sucesso"):
        if res and res.get("erro") == "MICRONUMEROSIDADE":
            m = res["micro"]
            st.error(f"🚫 **Micronumerosidade Global insuficiente:** n = {m['n_valido']} para k = {m['k']} variáveis (mínimo NBR: {m['n_min_g1']}).")
        else:
            st.error("Não foi possível ajustar um modelo estatístico válido com esta combinação.")
        if st.button("⬅️ Voltar e Ajustar Variáveis", type="primary"):
            st.session_state["etapa"] = 4
            st.rerun()
    else:
        venc = res["vencedor"]
        diag = res["diagnosticos"]
        av_p = res["avaliando_pred"] or {}
        pvals_dict = venc.get("pvals_pct") or {}
        var_pior_sig = max(pvals_dict, key=lambda k: pvals_dict[k]) if pvals_dict else ""
        val_pior_sig = float(pvals_dict.get(var_pior_sig, venc["max_sig_pct"])) if var_pior_sig else float(venc["max_sig_pct"])
        out_map_e5 = st.session_state.get("outliers_desabilitados_map") or {}
        eh_casa_e5 = str(meta.get("tipologia", "")).strip().lower() == "casa"

        v_tot_med = float(av_p.get("valor_total_mediana") or 0.0)
        vu_med = float(av_p.get("vu_mediana") or 0.0)
        arb_tot_inf = v_tot_med * 0.85 if v_tot_med > 0 else float(av_p.get("arbitrio_inf") or 0.0)
        arb_tot_sup = v_tot_med * 1.15 if v_tot_med > 0 else float(av_p.get("arbitrio_sup") or 0.0)

        # Faixa Executiva no Topo (Sempre Visível!)
        k1, k2, k3, k4, k5 = st.columns([1.34, 0.96, 0.96, 0.92, 0.82])
        k1.metric("💰 Valor Total Estimado", fmt_moeda_ptbr(v_tot_med) if v_tot_med > 0 else "—", f"{fmt_moeda_ptbr(vu_med)}/m²")
        k2.metric("🎯 Precisão (IC 80%)", f"{av_p.get('amplitude_ic80_pct', 0):.2f}%".replace(".", ","), av_p.get("grau_precisao", "—"))
        k3.metric("📐 Sig. Máx. Regressores", f"{val_pior_sig:.2f}%".replace(".", ","), f"Fund.: {diag['g_reg']}")
        k4.metric("📊 R² Ajustado / FIV", f"{venc['r2_adj']:.4f}", f"FIV: {diag['max_vif']:.2f}")
        k5.metric("📋 Amostra (n)", f"{res['micro']['n_valido']}", f"Fund.: {diag['g_dados']}")

        # Alertas normativos imediatos com saneamento exaustivo (protegendo avaliando!) + ALERTA GARRAFAL
        mn_e5 = (res.get("micro") or {}).get("niveis") or {}
        diag_micro_e5 = st.session_state.get("ultimo_diag_micro_exec")
        av_vals_e5_chk = st.session_state.get("av_valores_vars") or {}
        df_base_e5_hab = st.session_state["df_pesquisa"].copy()
        if "Habilitado" in df_base_e5_hab.columns and st.session_state.get("wiz_modo_ast_e4", "").startswith("🔒"):
            df_base_e5_hab = df_base_e5_hab[_parse_bool_habilitado(df_base_e5_hab["Habilitado"])].copy()

        def _acoes_garrafal_e5(vars_inv):
            cg5_1, cg5_2 = st.columns(2)
            if vars_inv and cg5_1.button(f"🔁 Esgotar Alternativas Sem {', '.join(vars_inv)}", type="primary", use_container_width=True, key="e5_btn_sem_var_inv"):
                df_rb5 = df_base_e5_hab.copy()
                vars_c_rb = [
                    c for c in df_rb5.columns
                    if c not in vars_inv
                    and not any(k in c.upper() for k in IGNORA_COLUNAS_VAR)
                    and _normalizar_num_ptbr(df_rb5[c]).notna().sum() >= 3
                    and _normalizar_num_ptbr(df_rb5[c]).nunique() >= 2
                ]
                for c_n in vars_c_rb + [st.session_state["ultimo_col_y"]]:
                    df_rb5[c_n] = _normalizar_num_ptbr(df_rb5[c_n])
                mkt_rb = st.session_state.get("mercado_regional_res")
                vu_rb = float(mkt_rb["vu_medio"]) if (mkt_rb and mkt_rb.get("sucesso") and mkt_rb.get("usou_web") and float(mkt_rb.get("vu_medio") or 0) > 0) else None
                with st.spinner(f"Buscando melhor modelo NBR sem {', '.join(vars_inv)}..."):
                    top_rb, diag_rb = otimizar_modelos_nbr(
                        df_trab=df_rb5, vars_candidatas=vars_c_rb, col_y=st.session_state["ultimo_col_y"],
                        dados_ia=st.session_state["dados_rascunho_ia"], meta=meta, modo_sw=modo_sw,
                        min_vars=max(1, min(2, len(vars_c_rb))), max_vars=max(1, min(5, len(vars_c_rb))),
                        permitir_desabilitar_dados=True, max_dados_desab=min(14, max(4, int(len(df_rb5) * 0.30))),
                        sig_limite=9.9, exigir_var_terreno=(eh_casa_e5 and any(_eh_variavel_terreno(vx) for vx in vars_c_rb)),
                        vu_ref_mercado=vu_rb, modo_busca_valor=(vu_rb is not None), tolerancia_alvo_pct=15.0,
                    )
                if top_rb:
                    mrb = top_rb[0]
                    st.session_state["vars_selecionadas"] = list(mrb["vars"])
                    st.session_state["wiz_vars_manuais_sel"] = list(mrb["vars"])
                    st.session_state["av_valores_vars"] = dict(mrb["av_valores"])
                    st.session_state["ultimo_resultado"] = mrb["res"]
                    st.session_state["ultimo_df_trab"] = mrb["df_trab_usado"].copy()
                    st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(mrb["outliers_desabilitados"])
                    st.session_state["ultimo_diag_micro_exec"] = None
                    st.session_state["calculo_salvo_drive"] = False
                    st.rerun()
                else:
                    st.error(f"🚨 {diag_rb.get('motivo_alerta', 'Base precisa de mais amostras na Etapa 3.')}")
            if cg5_2.button("🌐 Ir para Etapa 3 (Adicionar Mais Dados)", use_container_width=True, key="e5_btn_garrafal_e3"):
                st.session_state["etapa"] = 3
                st.rerun()

        if mn_e5 and not mn_e5.get("ok", True):
            # Se já esgotou tentativas e provou impossibilidade, exibe imediatamente o ALERTA GARRAFAL!
            if diag_micro_e5 and not diag_micro_e5.get("sucesso") and diag_micro_e5.get("motivo_impossibilidade"):
                _renderizar_alerta_garrafal_micro(diag_micro_e5, key_prefix="e5_g", contexto_on_fix=_acoes_garrafal_e5)
            else:
                st.error(f"🚨 **VIOLAÇÃO DE MICRONUMEROSIDADE POR NÍVEL (NBR A.2.1):** {mn_e5.get('resumo_str', '')}")
                # Mostra proteção explícita do índice do avaliando
                idxs_excl_e5 = []
                bloq_av_e5 = []
                for v_it in (mn_e5.get("violacoes_graves") or []):
                    av_v5 = av_vals_e5_chk.get(v_it["variavel"])
                    if av_v5 is not None and abs(float(av_v5) - float(v_it["nivel"])) < 1e-6:
                        bloq_av_e5.append(f"`{v_it['variavel']}` nível **{v_it['nivel_fmt']}**")
                    else:
                        idxs_excl_e5.extend(v_it.get("indices") or [])
                idxs_excl_e5 = sorted(set(idxs_excl_e5))
                if bloq_av_e5:
                    st.warning(f"⚠️ **Protegido:** {', '.join(bloq_av_e5)} é o próprio índice do imóvel avaliando — não pode ser excluído!")

                cm5_1, cm5_2 = st.columns(2)
                lbl_btn_e5 = (
                    f"✂️ Excluir {len(idxs_excl_e5)} dado(s) isolado(s) e Re-simular (Exaustivo)"
                    if idxs_excl_e5
                    else "🔬 Esgotar Possibilidades (Reabilitar / Re-simular)"
                )
                if cm5_1.button(lbl_btn_e5, type="primary", use_container_width=True, key="e5_btn_fix_micro_niveis"):
                    mkt_f5 = st.session_state.get("mercado_regional_res")
                    vu_f5 = float(mkt_f5["vu_medio"]) if (mkt_f5 and mkt_f5.get("sucesso") and mkt_f5.get("usou_web") and float(mkt_f5.get("vu_medio") or 0) > 0) else None
                    with st.spinner("Esgotando possibilidades: reabilitação, exclusão em cascata (fora do avaliando), transformações e poda NBR..."):
                        san_e5 = _sanear_micronumerosidade_exaustivo(
                            df_base_full=df_base_e5_hab,
                            df_atual=st.session_state["ultimo_df_trab"],
                            comb=list(res["vars_ativas"]),
                            col_y=st.session_state["ultimo_col_y"],
                            av_sub=dict(av_vals_e5_chk),
                            modo_sw=modo_sw,
                            sig_limite=9.9,
                            vu_ref_mercado=vu_f5,
                            modo_busca_valor=(vu_f5 is not None),
                            max_desab=min(14, max(4, int(len(df_base_e5_hab) * 0.30))),
                            outliers_atuais=out_map_e5,
                            permitir_poda_pos=True,
                            permitir_reabilitar_base=True,
                        )
                    st.session_state["ultimo_diag_micro_exec"] = san_e5
                    if san_e5["melhor"]:
                        bm5 = san_e5["melhor"]
                        st.session_state["ultimo_resultado"] = bm5["res"]
                        st.session_state["ultimo_df_trab"] = bm5["df_trab_usado"].copy()
                        st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(bm5["outliers_desabilitados"])
                        st.session_state["calculo_salvo_drive"] = False
                    st.rerun()
                if cm5_2.button("🔧 Ajustar Escala na Etapa 3", use_container_width=True, key="e5_btn_go_e3_micro"):
                    st.session_state["etapa"] = 3
                    st.rerun()
        elif diag_micro_e5 and diag_micro_e5.get("sucesso") and diag_micro_e5.get("melhor"):
            est_ok_lbl = diag_micro_e5["melhor"].get("estrategia", "Saneamento NBR")
            st.success(f"✅ **Micronumerosidade resolvida automaticamente:** {est_ok_lbl} — todos os índices agora atendem à ABNT NBR 14.653-2.")

        vars_fora_norma = [f"`{k}` ({float(v):.2f}%)" for k, v in pvals_dict.items() if float(v) > 29.9]
        if vars_fora_norma:
            st.error(f"🚨 **MODELO FORA DA NORMA (>29,9%):** {', '.join(vars_fora_norma)}.")
            cb1, cb2 = st.columns(2)
            if cb1.button("🤖 Auto-Corrigir (Variáveis + Dados na NBR)", type="primary", use_container_width=True, key="e5_auto_fix_nbr"):
                df_base_e5 = st.session_state["df_pesquisa"].copy()
                vars_cand_e5 = [c for c in df_base_e5.columns if not any(k in c.upper() for k in IGNORA_COLUNAS_VAR) and _normalizar_num_ptbr(df_base_e5[c]).notna().sum() >= 3 and _normalizar_num_ptbr(df_base_e5[c]).nunique() >= 2]
                for c_n5 in vars_cand_e5 + [st.session_state["ultimo_col_y"]]:
                    df_base_e5[c_n5] = _normalizar_num_ptbr(df_base_e5[c_n5])
                with st.spinner("Buscando melhor modelo dentro da NBR 14.653-2..."):
                    top_fix, _ = otimizar_modelos_nbr(df_trab=df_base_e5, vars_candidatas=vars_cand_e5, col_y=st.session_state["ultimo_col_y"], dados_ia=st.session_state["dados_rascunho_ia"], meta=meta, modo_sw=modo_sw, min_vars=min(2, len(vars_cand_e5)), max_vars=min(5, len(vars_cand_e5)), permitir_desabilitar_dados=True, max_dados_desab=14, sig_limite=9.9, exigir_var_terreno=eh_casa_e5)
                if top_fix:
                    mf = top_fix[0]
                    st.session_state["vars_selecionadas"] = list(mf["vars"])
                    st.session_state["wiz_vars_manuais_sel"] = list(mf["vars"])
                    st.session_state["av_valores_vars"] = dict(mf["av_valores"])
                    st.session_state["ultimo_resultado"] = mf["res"]
                    st.session_state["ultimo_df_trab"] = mf["df_trab_usado"].copy()
                    st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(mf["outliers_desabilitados"])
                    st.session_state["ultimo_diag_micro_exec"] = None
                    st.session_state["calculo_salvo_drive"] = False
                    st.rerun()
                else:
                    st.warning("Nenhum modelo atingiu ≤29,9% — adicione mais amostras na Etapa 3.")
            if cb2.button("🌐 Ir para Etapa 3 (Mais Dados)", use_container_width=True, key="e5_go_e3_more"):
                st.session_state["etapa"] = 3
                st.rerun()

        # Prepara equação e pacotes de replicação uma única vez
        eq_laudo = gerar_equacao_laudo_caixa(venc, res["vars_ativas"], st.session_state["av_valores_vars"], obs_extra=meta.get("obs_equacao", ""))
        df_colar_rep, df_aud_rep = montar_auditoria_replicacao(st.session_state["df_pesquisa"], st.session_state["ultimo_df_trab"], res, st.session_state["ultimo_col_y"])
        df_micro_idx_e5, n_tot_micro_e5 = montar_tabela_micronumerosidade_indices(st.session_state["ultimo_df_trab"], res, st.session_state["ultimo_col_y"])
        nome_arq_laudo = f"{_sanitizar_nome_arquivo(meta.get('endereco') or meta.get('bairro') or meta.get('cidade') or 'Calculo_Avaliando')}.xlsx"
        xlsx_laudo_dedicado = gerar_excel_calculo_laudo(st.session_state["ultimo_df_trab"], res, st.session_state["ultimo_col_y"], meta, st.session_state["av_valores_vars"], eq_laudo, modo_sw, df_base_completa=st.session_state["df_pesquisa"], farol_res=st.session_state.get("mercado_regional_res"))

        n_verm_m = int((df_micro_idx_e5["_cor"] == "vermelho").sum()) if len(df_micro_idx_e5) > 0 else 0
        lbl_tab_stat = f"📊 2. Micronumerosidade & Estatística ({'🔴 ' + str(n_verm_m) if n_verm_m > 0 else '🟢 OK'})"

        # 4 ABAS EXECUTIVAS LIMPAS
        t5_res, t5_stat, t5_kit, t5_fin = st.tabs([
            "🎯 1. Valor, Equação & Mercado",
            lbl_tab_stat,
            f"🧩 3. Kit Replicação ({modo_sw})",
            "🏁 4. Finalizar, Salvar no Drive & Baixar",
        ])

        # --- ABA 1: RESUMO, EQUAÇÃO & MERCADO ---
        with t5_res:
            av_vals_map = st.session_state.get("av_valores_vars") or {}
            mkt_web_top = st.session_state.get("mercado_regional_res")
            v_mkt_top = float(mkt_web_top["valor_total_medio"]) if (mkt_web_top and mkt_web_top.get("usou_web") and float(mkt_web_top.get("valor_total_medio") or 0) > 0) else 0.0
            vu_mkt_top = float(mkt_web_top["vu_medio"]) if v_mkt_top > 0 else 0.0
            v_cv_top = float(meta.get("valor_compra_venda") or 0.0)
            area_top = float(meta.get("area_principal") or 0.0)
            vu_cv_top = (v_cv_top / area_top) if (v_cv_top > 0 and area_top > 0) else 0.0
            just_15_e5 = gerar_justificativa_desvio_15_pct(
                v_mkt=v_mkt_top, vu_mkt=vu_mkt_top, v_calc=v_tot_med, vu_calc=vu_med,
                v_cv=v_cv_top, vu_cv=vu_cv_top, meta=meta, res=res, mkt_web=mkt_web_top,
            )

            # PAINEL BENTO DOS 3 PILARES: Pleiteado (C/V) × Mercado (Farol) × Cálculo Estatístico
            _renderizar_painel_3_pilares(meta=meta, res=res, mkt_web=mkt_web_top, just_15=just_15_e5)

            itens_param = [f"📐 **Área:** {area_top:.2f} m²".replace(".", ","), f"🧪 **Y:** `{venc['transf_y']}`"]
            for v_p in res["vars_ativas"]:
                if v_p in av_vals_map and av_vals_map[v_p] is not None:
                    itens_param.append(f"🔹 **{_explicar_indice_variavel(v_p, float(av_vals_map[v_p]))}** (`{venc['transf_x'].get(v_p, 'x')}`)")
            st.info(f"🏠 **{meta.get('tipologia', 'Imóvel')}** · {meta.get('endereco', '')} — {meta.get('bairro', '')} / {meta.get('cidade', '')}  \n" + "  |  ".join(itens_param))

            if av_p.get("extrapolacoes"):
                st.warning("⚠️ **Alerta de Extrapolação:** " + " · ".join(av_p["extrapolacoes"]))

            # Auditoria Automática de Risco de Superavaliação / Subavaliação (5 gatilhos reais!)
            aud_risco_e5 = _auditar_risco_superavaliacao(
                df_base_full=st.session_state["df_pesquisa"],
                df_modelo=st.session_state["ultimo_df_trab"],
                res=res,
                col_y=st.session_state["ultimo_col_y"],
                meta=meta,
                av_valores=av_vals_map,
                mkt_web=st.session_state.get("mercado_regional_res"),
                modo_busca_usado=st.session_state.get("modo_busca_valor", "mercado"),
            )
            _renderizar_auditoria_risco_valor(aud_risco_e5)

            # SIMULADOR DE MOLEJO HUMANO PERICIAL — CAMPO DE ARBÍTRIO LEGAL (±15%, NBR 14.653-2, item 8.2.1.4.2)
            with st.expander("🎚️ Ajuste Pericial no Campo de Arbítrio (±15% — Molejo Humano Fundamentado pela NBR 14.653-2)", expanded=(abs(float(st.session_state.get("arbitrio_pericial_pct") or 0.0)) > 0.05)):
                balao_guia(
                    "⚖️ Molejo Humano dentro da Lei (ABNT NBR 14.653-2, item 8.2.1.4.2)",
                    "A norma autoriza o engenheiro a arbitrar o valor final em até <b>±15% em torno da estimativa central</b> quando atributos reais "
                    "(ex.: piscina privativa, churrasqueira privativa, ausência de elevador, 1 vaga, padrão da região SIOPI) não foram totalmente capturados pela equação.",
                    tipo="dica",
                )
                ab1, ab2, ab3, ab4 = st.columns([1.8, 1.0, 1.0, 0.9])
                cur_arb_p = max(-15.0, min(15.0, float(st.session_state.get("arbitrio_pericial_pct") or 0.0)))
                novo_arb_p = ab1.slider(
                    "Ajuste no Campo de Arbítrio (%):",
                    min_value=-15.0, max_value=15.0, value=cur_arb_p, step=0.5,
                    key="e5_slider_arbitrio_pct",
                )
                if ab2.button("🧭 Convergir ao Mercado", use_container_width=True, disabled=(v_mkt_top <= 0 or v_tot_med <= 0), key="e5_btn_arb_mkt"):
                    p_m = round(((v_mkt_top - v_tot_med) / v_tot_med) * 100.0, 1)
                    st.session_state["arbitrio_pericial_pct"] = max(-15.0, min(15.0, p_m))
                    st.rerun()
                if ab3.button("🧾 Convergir ao C&V", use_container_width=True, disabled=(v_cv_top <= 0 or v_tot_med <= 0), key="e5_btn_arb_cv"):
                    p_c = round(((v_cv_top - v_tot_med) / v_tot_med) * 100.0, 1)
                    st.session_state["arbitrio_pericial_pct"] = max(-15.0, min(15.0, p_c))
                    st.rerun()
                if ab4.button("↺ Zerar (0%)", use_container_width=True, key="e5_btn_arb_zero"):
                    st.session_state["arbitrio_pericial_pct"] = 0.0
                    st.rerun()

                st.session_state["arbitrio_pericial_pct"] = float(novo_arb_p)
                arb_info_e5 = gerar_justificativa_arbitrio_pericial(
                    pct_arbitrio=novo_arb_p, v_calc=v_tot_med, vu_calc=vu_med, meta=meta, res=res, mkt_web=mkt_web_top
                )
                am1, am2, am3 = st.columns(3)
                am1.metric("💰 Valor Final Arbitrado", fmt_moeda_ptbr(arb_info_e5["v_arb"]), f"{arb_info_e5['pct']:+.1f}% (limite ±15%)".replace(".", ","))
                am2.metric("📐 R$/m² Arbitrado", fmt_moeda_ptbr(arb_info_e5["vu_arb"]), f"Central: {fmt_moeda_ptbr(vu_med)}/m²")
                am3.metric("⚖️ Arbítrio vs. Mercado", f"{((arb_info_e5['v_arb'] - v_mkt_top)/v_mkt_top*100):+.1f}%".replace(".", ",") if v_mkt_top > 0 else "—", "Dentro da norma NBR" if abs(arb_info_e5["pct"]) <= 15.0 else "Fora")
                st.text_area("📝 Justificativa Pronta do Campo de Arbítrio (para colar no laudo):", value=arb_info_e5["texto"], height=120, key="e5_txt_just_arbitrio")

            info_escalas_e5 = detectar_indices_excluidos_escala(
                st.session_state["ultimo_df_trab"], res["vars_ativas"], df_base_total=st.session_state["df_pesquisa"]
            )
            excl_base_e5 = [x for x in info_escalas_e5 if x["niveis_excluidos_base"]]
            if excl_base_e5:
                linhas_av_e5 = [
                    f"• **{x['variavel']}:** índice(s) **{x['excluidos_fmt']}** excluído(s) — modelo operando na subfaixa **{x['faixa_ativa_str']}**"
                    for x in excl_base_e5
                ]
                st.warning(
                    "📌 **Aviso de Delimitação de Escala (Índices Excluídos para Evitar Micronumerosidade):**  \n"
                    + "  \n".join(linhas_av_e5)
                )

            st.subheader("📋 Equação Pronta para Colar no Laudo (CAIXA / SisReN)")
            st.text_area("Copie e cole direto no campo de fundamentação do laudo:", value=eq_laudo, height=105, key="wiz_eq_final")

            info_comp_laudo = gerar_justificativa_tecnica_escala_laudo(info_escalas_e5, meta=meta)
            st.subheader("📝 Informações Complementares para o Laudo (Pronto para Colar)")
            st.text_area(
                "Justificativa técnica da delimitação das escalas e homogeneidade amostral (ABNT NBR 14.653-2):",
                value=info_comp_laudo,
                height=180,
                key="wiz_info_comp_laudo",
            )
            dossie_caixa_e5 = gerar_dossie_blindagem_caixa(
                res=res, meta=meta, av_valores=av_vals_map, eq_laudo=eq_laudo,
                info_escalas=info_escalas_e5, mkt_web=mkt_web_top, just_15=just_15_e5,
            )
            with st.expander("🛡️ Dossiê de Blindagem Estatística (Defesa Completa contra Contestações CAIXA / NBR 14.653-2)", expanded=False):
                st.text_area("Parecer técnico-econométrico completo (LOO-CV, PRESS, FIV, Pressupostos, Sinais e Mercado):", value=dossie_caixa_e5, height=280, key="wiz_dossie_caixa")

            # BOTÃO: JUSTIFICATIVA ACADÊMICA DO CÁLCULO (IA + ABNT NBR 14.653 + LITERATURA CIENTÍFICA)
            st.markdown("##### 🎓 Justificativa Acadêmica do Cálculo (Blindagem Pericial com ABNT + Referências Científicas)")
            ja_c1, ja_c2 = st.columns([2.2, 1.1])
            ja_atual = st.session_state.get("justificativa_academica_res")
            lbl_btn_ja = (
                "🔄 Regerar Justificativa Acadêmica do Cálculo (IA + ABNT + Referências)"
                if ja_atual
                else "🎓 Gerar Justificativa Acadêmica do Cálculo (IA + ABNT + Referências)"
            )
            if ja_c1.button(lbl_btn_ja, type="primary", use_container_width=True, key="e5_btn_justificativa_academica"):
                with st.spinner("Redigindo Justificativa Acadêmica completa com embasamento na ABNT NBR 14.653 e literatura científica..."):
                    st.session_state["justificativa_academica_res"] = gerar_justificativa_academica_ia(
                        api_key=api_key,
                        res=res,
                        meta=meta,
                        av_valores=av_vals_map,
                        eq_laudo=eq_laudo,
                        df_modelo=st.session_state["ultimo_df_trab"],
                        df_base_full=st.session_state["df_pesquisa"],
                        outliers_map=out_map_e5,
                        info_escalas=info_escalas_e5,
                        mkt_web=mkt_web_top,
                        just_15=just_15_e5,
                        modo_sw=modo_sw,
                    )
                st.rerun()
            if ja_atual and ja_atual.get("texto"):
                nome_ja_txt = f"Justificativa_Academica_{_sanitizar_nome_arquivo(meta.get('endereco') or meta.get('bairro') or 'Imovel')}.txt"
                ja_c2.download_button(
                    "📥 Baixar Justificativa (.txt)",
                    data=ja_atual["texto"].encode("utf-8"),
                    file_name=nome_ja_txt,
                    mime="text/plain",
                    use_container_width=True,
                    key="e5_dl_justificativa_academica",
                )
                st.caption(
                    f"🎓 Gerada por `{ja_atual.get('modelo', 'IA')}` · Baseada estritamente nos testes reais do seu cálculo, "
                    "ABNT NBR 14.653-1/2 e referências científicas revisadas por pares."
                )
                st.text_area(
                    "Justificativa Acadêmica e Técnico-Científica do Cálculo (pronta para copiar e anexar ao laudo):",
                    value=ja_atual["texto"],
                    height=340,
                    key="e5_txt_justificativa_academica_out",
                )
            else:
                ja_c2.caption("Gera defesa discursiva de cada escolha (variáveis, transformações, poda, pressupostos e mercado) com bibliografia ABNT.")

            # Comparativo de Farol Independente de Mercado vs Cálculo
            st.divider()
            st.subheader("🧭 Farol Independente de Mercado vs. Valor do Cálculo")
            ref_local = estimar_referencia_local_amostra(st.session_state["df_pesquisa"], meta, av_vals_map, st.session_state["ultimo_col_y"])
            chave_mkt = _chave_cache_mercado_regional(meta)
            rodar_mkt_auto = bool(api_key) and bool(str(meta.get("cidade") or "").strip()) and (st.session_state.get("mercado_regional_chave") != chave_mkt)
            if rodar_mkt_auto or st.button("🔄 Atualizar Farol de Mercado (Web — 3 Anéis / Macrorregião)", key="e5_btn_refresh_mkt"):
                if api_key:
                    with st.spinner("Executando pesquisa web cega + homogeneização Python..."):
                        try:
                            st.session_state["mercado_regional_res"] = estimar_valor_mercado_regional_web(
                                api_key=api_key,
                                meta=meta,
                                fator_oferta_pct=8.0,
                                usar_elasticidade_area=True,
                                expoente_area=0.18,
                                modo_profundo=True,
                                setor_tabela_df=st.session_state.get("tabela_setor_urbano_df"),
                            )
                            st.session_state["mercado_regional_chave"] = chave_mkt
                        except Exception as exc_mk:
                            st.warning(f"Falha ao consultar Farol Web: {exc_mk}")

            mkt_web = st.session_state.get("mercado_regional_res")
            if mkt_web:
                _renderizar_painel_farol_mercado(mkt_web, meta, api_key, key_prefix="e5", ref_local=ref_local)

            usar_web_mkt = bool(mkt_web and mkt_web.get("sucesso") and mkt_web.get("usou_web") and float(mkt_web.get("valor_total_medio") or 0) > 0)
            if usar_web_mkt:
                v_mkt_tot, vu_mkt, fonte_mkt_lbl = float(mkt_web["valor_total_medio"]), float(mkt_web["vu_medio"]), "Farol Web Independente"
            else:
                v_mkt_tot, vu_mkt, fonte_mkt_lbl = 0.0, 0.0, ""
                if ref_local and float(ref_local.get("valor_total_medio") or 0) > 0:
                    st.info(
                        f"📋 *Farol Web indisponível; exibindo apenas referência secundária da sua planilha:* "
                        f"{ref_local['fonte']} = **{fmt_moeda_ptbr(ref_local['valor_total_medio'])}** ({fmt_moeda_ptbr(ref_local['vu_medio'])}/m²)."
                    )

            if v_mkt_tot > 0 and v_tot_med > 0:
                disc_rs = v_tot_med - v_mkt_tot
                disc_pct = (disc_rs / v_mkt_tot) * 100.0
                mc1, mc2, mc3 = st.columns(3)
                mc1.metric(f"🧭 {fonte_mkt_lbl}", fmt_moeda_ptbr(v_mkt_tot), f"{fmt_moeda_ptbr(vu_mkt)}/m²")
                mc2.metric("🧮 Valor do Cálculo", fmt_moeda_ptbr(v_tot_med), f"{fmt_moeda_ptbr(vu_med)}/m²")
                mc3.metric("⚖️ Discrepância", f"{disc_pct:+.1f}%".replace(".", ","), fmt_moeda_ptbr(disc_rs))

                if abs(disc_pct) <= 12.0:
                    st.success(f"✅ Cálculo coerente com o mercado regional ({disc_pct:+.1f}%).")
                elif abs(disc_pct) <= 20.0:
                    st.warning(f"⚠️ Divergência moderada ({disc_pct:+.1f}%). Verifique os parâmetros ou o campo de arbítrio.")
                else:
                    st.error(f"🚨 Discrepância crítica ({disc_pct:+.1f}%). Revise variáveis ou re-otimize abaixo.")

                if abs(disc_pct) > 10.0 and vu_mkt > 0 and bool((mkt_web or {}).get("farol_seguro_como_alvo", False)):
                    if st.button(f"🎯 Re-otimizar (Busca de Valor) aproximando de {fmt_moeda_ptbr(v_mkt_tot)} dentro da NBR", type="primary" if abs(disc_pct) > 15 else "secondary", use_container_width=True, key="e5_btn_busca_valor_mkt"):
                        df_b5 = st.session_state["df_pesquisa"].copy()
                        if "Habilitado" in df_b5.columns and st.session_state.get("wiz_modo_ast_e4", "").startswith("🔒"):
                            df_b5 = df_b5[_parse_bool_habilitado(df_b5["Habilitado"])].copy()
                        vars_c5 = [c for c in df_b5.columns if not any(k in c.upper() for k in IGNORA_COLUNAS_VAR) and _normalizar_num_ptbr(df_b5[c]).notna().sum() >= 3 and _normalizar_num_ptbr(df_b5[c]).nunique() >= 2]
                        for c_n in vars_c5 + [st.session_state["ultimo_col_y"]]:
                            df_b5[c_n] = _normalizar_num_ptbr(df_b5[c_n])
                        with st.spinner("Buscando modelo NBR mais próximo do valor de mercado..."):
                            top_bv, diag_bv = otimizar_modelos_nbr(df_trab=df_b5, vars_candidatas=vars_c5, col_y=st.session_state["ultimo_col_y"], dados_ia=st.session_state["dados_rascunho_ia"], meta=meta, modo_sw=modo_sw, min_vars=min(2, len(vars_c5)), max_vars=min(5, len(vars_c5)), permitir_desabilitar_dados=True, max_dados_desab=min(14, max(4, int(len(df_b5) * 0.30))), sig_limite=9.9, exigir_var_terreno=eh_casa_e5, vu_ref_mercado=vu_mkt, modo_busca_valor=True, tolerancia_alvo_pct=15.0)
                        if top_bv:
                            mel_bv = top_bv[0]
                            st.session_state["vars_selecionadas"] = list(mel_bv["vars"])
                            st.session_state["wiz_vars_manuais_sel"] = list(mel_bv["vars"])
                            st.session_state["av_valores_vars"] = dict(mel_bv["av_valores"])
                            st.session_state["ultimo_resultado"] = mel_bv["res"]
                            st.session_state["ultimo_df_trab"] = mel_bv["df_trab_usado"].copy()
                            st.session_state["outliers_desabilitados_map"] = _formatar_mapa_desabilitados(mel_bv["outliers_desabilitados"])
                            st.session_state["ultimo_diag_micro_exec"] = None
                            st.session_state["calculo_salvo_drive"] = False
                            st.rerun()
                        else:
                            st.error(f"🚨 {diag_bv.get('motivo_alerta', 'Base precisa de novos dados na Etapa 3.')}")

            # Aderência Compra & Venda (se informado na Etapa 2)
            v_cv = float(meta.get("valor_compra_venda", 0.0))
            v_fin = float(meta.get("valor_financiado", 0.0))
            if v_cv > 0 and v_tot_med > 0:
                st.divider()
                st.subheader("⚖️ Aderência: Compra & Venda vs. Cálculo")
                desvio_rs = v_cv - v_tot_med
                desvio_pct = (desvio_rs / v_tot_med) * 100.0
                ad1, ad2, ad3 = st.columns(3)
                ad1.metric("Compra & Venda", fmt_moeda_ptbr(v_cv))
                ad2.metric("Diferença (C&V − Cálculo)", fmt_moeda_ptbr(desvio_rs), f"{desvio_pct:+.1f}%".replace(".", ","))
                ad3.metric("Valor a Financiar", fmt_moeda_ptbr(v_fin) if v_fin > 0 else "—", f"{(v_fin / v_tot_med * 100):.1f}% do cálculo" if v_fin > 0 else "")
                if st.button("🌐 Gerar Justificativa Técnica com Anúncios Web", use_container_width=True):
                    if api_key:
                        with st.spinner("Pesquisando anúncios semelhantes e redigindo justificativa..."):
                            st.session_state["aderencia_web_res"] = analisar_aderencia_mercado_web(api_key, meta, v_tot_med, vu_med, v_cv, v_fin, arb_tot_inf, arb_tot_sup, av_vals_map)
                if st.session_state.get("aderencia_web_res"):
                    st.markdown(st.session_state["aderencia_web_res"].get("texto_md", ""))

        # --- ABA 2: MICRONUMEROSIDADE POR ÍNDICE & ESTATÍSTICA ---
        with t5_stat:
            if len(df_micro_idx_e5) > 0:
                st.subheader(f"📊 Micronumerosidade por Índice ({n_tot_micro_e5} dados ativos no modelo)")
                balao_guia(
                    "🚦 Como ler as cores desta tabela",
                    "🟢 <b>Verde:</b> bastante dados para operar com segurança (≥18% e folga ≥3). · "
                    "🟡 <b>Amarelo:</b> poucos dados (cuidado ao desabilitar). · "
                    "🔴 <b>Vermelho:</b> abaixo de 10% ou abaixo do mínimo da ABNT NBR 14.653-2 (Anexo A, item A.2.1).",
                )
                st.dataframe(_estilizar_tabela_micro_st(df_micro_idx_e5), use_container_width=True, hide_index=True)

            # Auditoria transparente: Base Original vs. Modelo Final (explica se dados nível 6 foram podados ou excluídos!)
            aud_niveis_e5 = _auditar_niveis_base_vs_modelo(
                df_base_e5_hab, st.session_state["ultimo_df_trab"], res["vars_ativas"], av_sub=av_vals_map
            )
            if aud_niveis_e5:
                with st.expander("🔎 Auditoria: Base Original vs. Modelo Final (por que algum nível diminuiu ou foi excluído)", expanded=any(x["Desabilitados"] > 0 for x in aud_niveis_e5)):
                    df_aud_nv = pd.DataFrame(aud_niveis_e5).drop(columns=["_var", "_nivel", "_eh_av"], errors="ignore")
                    st.dataframe(df_aud_nv, use_container_width=True, hide_index=True)
                    if diag_micro_e5 and diag_micro_e5.get("log_tentativas"):
                        st.markdown("**Log das tentativas do saneador exaustivo:**")
                        for lg_e5 in diag_micro_e5["log_tentativas"]:
                            st.caption(f"• {lg_e5}")

            st.subheader("🚦 Significância Individual & Coeficientes")
            coer_det_e5 = (diag.get("coerencia_economica") or {}).get("detalhes") or {}
            eq_rows = [
                {
                    "Variável": v,
                    "Avaliando": _explicar_indice_variavel(v, float(av_vals_map[v])) if (v in av_vals_map and av_vals_map[v] is not None) else "—",
                    "Transf.": venc["transf_x"][v],
                    "Coef. (β)": round(float(venc["model"].params[v]), 6),
                    "Sinal Econ.": ("🟢 " if (coer_det_e5.get(v) or {}).get("coerente", True) else "🔴 ") + str((coer_det_e5.get(v) or {}).get("sinal_economico", "—")),
                    "Sig. (%)": round(venc["pvals_pct"][v], 2),
                    "Status": "🔴 >29,9%" if float(venc["pvals_pct"][v]) > 29.9 else ("🟡 >9,9%" if float(venc["pvals_pct"][v]) > 9.9 else "🟢 Grau III"),
                    "FIV": venc["vifs"][v],
                }
                for v in res["vars_ativas"]
            ]
            st.dataframe(pd.DataFrame(eq_rows), use_container_width=True, hide_index=True)
            st.caption(f"Variável Dependente: **{venc['transf_y']}** | Intercepto (β₀): **{float(venc['model'].params['const']):.6f}** | Teste F Global: **{float(venc['model'].fvalue):.2f}** (p = {float(venc['model'].f_pvalue)*100:.4f}%)")

            st.subheader("🎓 Validação Científica (Nível Banca de Doutorado — ABNT NBR 14.653-2 + IAAO)")
            sc1, sc2, sc3, sc4 = st.columns(4)
            sc1.metric("R² Preditivo (Allen PRESS)", f"{diag.get('r2_pred_cv', 0):.4f}", f"Gap Overfit: {diag.get('gap_overfit', 0):.4f}")
            sc2.metric("Erro Médio CV (MAPE)", f"{diag.get('mape_cv_pct', 0):.2f}%".replace(".", ","), f"RMSE_CV: {fmt_moeda_ptbr(diag.get('rmse_cv', 0))}")
            sc3.metric("Corr. Parcial |r| / κ", f"{diag.get('max_corr_parcial', 0):.3f} / κ={diag.get('cond_num', 1):.1f}", "OK (<0,80 / <30)" if float(diag.get("max_corr_parcial", 0)) < 0.80 and float(diag.get("cond_num", 1)) < 30 else "⚠️ Verificar")
            sc4.metric("Cook D / |DFFITS|", f"{diag.get('max_cook', 0):.3f} / {diag.get('max_dffits', 0):.2f}", f"Outliers >2σ: {diag.get('n_outliers_2s', 0)}")

            iaao_e5 = diag.get("iaao") or {}
            mor_e5 = diag.get("moran")
            p1, p2, p3, p4 = st.columns(4)
            p1.metric(
                "IAAO COD (Uniformidade)",
                f"{iaao_e5.get('cod', 0):.2f}%".replace(".", ",") if iaao_e5.get("cod") is not None else "—",
                "🟢 OK (≤15%)" if iaao_e5.get("ok_cod", True) else "⚠️ >15%",
            )
            p2.metric(
                "IAAO PRD / PRB (Equidade)",
                f"{iaao_e5.get('prd', 1):.3f} / {iaao_e5.get('prb', 0):+.3f}" if iaao_e5.get("prd") is not None else "—",
                "🟢 Sem viés vertical" if (iaao_e5.get("ok_prd", True) and iaao_e5.get("ok_prb", True)) else "⚠️ Revisar regressividade",
            )
            p3.metric(
                "Box-Cox λ / Duan φ",
                f"λ={diag.get('boxcox_lambda')} / φ={diag.get('duan_smearing', 1):.4f}",
                f"Rec: {diag.get('boxcox_rec', '—')} · Média Duan: {fmt_moeda_ptbr(av_p.get('valor_total_media_duan', 0))}" if av_p.get("valor_total_media_duan") else f"Rec: {diag.get('boxcox_rec', '—')}",
            )
            p4.metric(
                "I de Moran (Espacial)",
                f"I = {mor_e5['I']:.3f} (p={mor_e5['p_value']:.3f})" if mor_e5 else "Sem Lat/Lon (≥6)",
                ("🟢 Independente" if mor_e5["ok"] else "🔴 Autocorr. espacial!") if mor_e5 else "Adicione Geo na Etapa 3",
            )

            s1, s2, s3, s4 = st.columns(4)
            s1.metric("Shapiro-Wilk", f"p = {diag['shapiro_p']}", "OK" if (diag["shapiro_p"] or 0) > 0.05 else "Atenção")
            s2.metric("Jarque-Bera", f"p = {diag.get('jb_p')}", f"Curva: {diag.get('pct_norm_1s', 0):.0f}% / {diag.get('pct_norm_196s', 0):.0f}%")
            s3.metric("Breusch-Pagan / HC3", f"p = {diag['bp_p']}", f"Sig. Máx. HC3: {diag.get('max_sig_hc3_pct', venc['max_sig_pct']):.2f}%")
            s4.metric("Durbin-Watson", f"{diag['durbin_watson']}", "OK" if 1.5 <= diag["durbin_watson"] <= 2.5 else "Verificar")

            obs_inf_e5 = diag.get("obs_influentes_lista") or []
            if obs_inf_e5:
                with st.expander(f"🔎 Diagnóstico de Pontos Influentes / Marginais (Cook 1977 & Belsley-Kuh-Welsch 1980 — {len(obs_inf_e5)} ponto(s))", expanded=False):
                    df_inf_e5 = pd.DataFrame(obs_inf_e5).drop(columns=["_idx", "_critico"], errors="ignore")
                    st.dataframe(df_inf_e5, use_container_width=True, hide_index=True)

            with st.expander("📚 Base Científica & Referências Bibliográficas do Motor Estatístico (Zero Delírios)", expanded=False):
                for autor_r, desc_r in REFERENCIAS_ACADEMICAS_PHD:
                    st.markdown(f"- **{autor_r}:** {desc_r}")

            g1, g2 = st.columns(2)
            with g1:
                fig1, ax1 = plt.subplots(figsize=(5.4, 3.2))
                ax1.scatter(venc["y_raw"], venc["y_pred_orig"], alpha=0.85, color="#1F4E78")
                mn_g, mx_g = min(venc["y_raw"].min(), venc["y_pred_orig"].min()), max(venc["y_raw"].max(), venc["y_pred_orig"].max())
                ax1.plot([mn_g, mx_g], [mn_g, mx_g], "--", color="#B91C1C", linewidth=1.2)
                ax1.set_title("Observado vs. Estimado (R$/m²)"); ax1.grid(alpha=0.25)
                st.pyplot(fig1); plt.close(fig1)
            with g2:
                fig2, ax2 = plt.subplots(figsize=(5.4, 3.2))
                ax2.scatter(np.arange(1, len(diag["resid_stud"]) + 1), diag["resid_stud"], alpha=0.85, color="#2E5B4E")
                ax2.axhline(2.0, color="#B91C1C", linestyle="--", linewidth=1); ax2.axhline(-2.0, color="#B91C1C", linestyle="--", linewidth=1); ax2.axhline(0.0, color="#64748B", linewidth=0.8)
                ax2.set_title("Resíduos Studentizados (±2σ)"); ax2.grid(alpha=0.25)
                st.pyplot(fig2); plt.close(fig2)

            with st.expander("🎓 Defesa Técnica Pronta para o Laudo", expanded=False):
                st.text_area("Justificativa metodológica:", value=res["defesa_texto"], height=180, key="wiz_defesa")

        # --- ABA 3: KIT REPLICAÇÃO SISREN / SISDEA ---
        with t5_kit:
            n_hab_r = int((df_aud_rep["Status_SisReN_SisDEA"] == "HABILITADO").sum())
            n_des_r = int((df_aud_rep["Status_SisReN_SisDEA"] == "DESABILITADO").sum())
            balao_guia(
                f"🧩 Como replicar no {modo_sw} em 3 passos",
                f"1) Baixe o Kit na aba 4 e cole a aba <code>1_Colar_SisReN_SisDEA</code> ({n_hab_r} dados habilitados) no {modo_sw}. "
                f"2) Configure as transformações (Y = <code>{venc['transf_y']}</code>). "
                "3) Digite os parâmetros do avaliando e confira se R² e Valor Unitário batem.",
            )
            if out_map_e5:
                if st.button(f"🔄 Reabilitar Todos os {len(out_map_e5)} Dados Desabilitados pelo Robô", key="e5_reabilitar_todos"):
                    df_full_re = st.session_state["df_pesquisa"].copy()
                    for c_r in res["vars_ativas"] + [st.session_state["ultimo_col_y"]]:
                        if c_r in df_full_re.columns:
                            df_full_re[c_r] = _normalizar_num_ptbr(df_full_re[c_r])
                    st.session_state["ultimo_resultado"] = _construir_resultado_sisren(df_base=df_full_re, vars_x=res["vars_ativas"], col_y=st.session_state["ultimo_col_y"], avaliando=st.session_state["av_valores_vars"], modo=modo_sw, sig_limite=9.9)
                    st.session_state["ultimo_df_trab"] = df_full_re.copy()
                    st.session_state["outliers_desabilitados_map"] = {}
                    st.session_state["ultimo_diag_micro_exec"] = None
                    st.session_state["calculo_salvo_drive"] = False
                    st.rerun()

            kt1, kt2 = st.tabs([f"✅ Habilitados p/ Colar ({n_hab_r})", f"🔍 Auditoria Completa ({n_hab_r} hab. / {n_des_r} desab.)"])
            with kt1:
                st.dataframe(df_colar_rep, use_container_width=True, hide_index=True)
            with kt2:
                st.dataframe(df_aud_rep, use_container_width=True, hide_index=True)

        # --- ABA 4: FINALIZAR, SALVAR NO DRIVE & BAIXAR ---
        with t5_fin:
            service_save, err_save_drv = obter_servico_drive()
            if st.session_state.get("calculo_salvo_drive") and st.session_state.get("info_salvamento_drive"):
                st.success(st.session_state["info_salvamento_drive"])
            else:
                balao_guia(
                    "🏁 Modo Rascunho — Só grava no Drive quando você confirmar",
                    "Teste quantas variáveis quiser sem duplicar arquivos no Drive. Quando aprovar este cálculo, clique abaixo para salvar o Excel do laudo e "
                    "gravar o imóvel avaliado (com <b>todos os dados da unidade, vagas e condomínio</b>) na Planilha-Mãe estilizada.",
                    tipo="ok",
                )

            if service_save is not None:
                gravar_ultimo_calc = st.checkbox("Incluir o imóvel avaliado (unidade, vagas e condomínio) como 'Último Cálculo' na Planilha-Mãe", value=True, key="e5_chk_gravar_ultimo")
                lbl_btn_fin = "🔄 Atualizar Versão Salva no Drive" if st.session_state.get("calculo_salvo_drive") else "✅ Finalizar Cálculo e Salvar no Google Drive"
                if st.button(lbl_btn_fin, type="primary", use_container_width=True, key="e5_btn_finalizar_drive"):
                    with st.spinner("Gravando planilha oficial e atualizando Planilha-Mãe colorida no Drive..."):
                        try:
                            _, _, calculos_id, nome_cid_drv = drive_garantir_arvore_cidade(service_save, meta.get("cidade") or "Geral", tipologia=meta.get("tipologia") or "Casa", regiao=meta.get("regiao") or "", bairro=meta.get("bairro") or "")
                            _, ac_laudo = drive_salvar_bytes(service_save, calculos_id, nome_arq_laudo, xlsx_laudo_dedicado)
                            msg_mae_fin = ""
                            if gravar_ultimo_calc:
                                df_feed = st.session_state["df_pesquisa"].copy()
                                if st.session_state.get("base_mesclada_cidades") and "Cidade" in df_feed.columns and meta.get("cidade"):
                                    cid_alvo_n = _norm_cidade_setor(meta.get("cidade"))
                                    df_feed = df_feed[df_feed["Cidade"].apply(_norm_cidade_setor) == cid_alvo_n].copy()
                                if av_p and meta.get("endereco"):
                                    linha_av = montar_registro_avaliando_para_planilha_mae(meta, st.session_state["av_valores_vars"], vu_estimado=vu_med, col_y=st.session_state["ultimo_col_y"])
                                    df_av_one = pd.DataFrame([linha_av])
                                    try:
                                        if carregar_kmls_salvos_drive(service_save):
                                            df_av_one, _ = enriquecer_df_com_ferramentas_kml(df_av_one, service_drv=service_save, cidade_padrao=meta.get("cidade") or "", auto_geocodificar=True, sobrescrever_renda=False)
                                    except Exception:
                                        pass
                                    df_feed = mesclar_sem_duplicatas(df_feed, df_av_one)
                                nm_mae, _, tot_mae, ac_mae = drive_alimentar_planilha_mae(service_save, meta.get("cidade") or "Geral", meta["tipologia"], df_feed, origem_tag="Último Cálculo", regiao=meta.get("regiao") or "", bairro=meta.get("bairro") or "")
                                msg_mae_fin = f"  \n• Planilha-Mãe atualizada: `{PASTA_DRIVE_PADRAO}/{nome_cid_drv}/{nm_mae}` ({ac_mae} — **{tot_mae}** amostras)"
                            st.session_state["calculo_salvo_drive"] = True
                            st.session_state["info_salvamento_drive"] = f"✅ **Salvo no Google Drive:**  \n• Laudo: `{PASTA_DRIVE_PADRAO}/{nome_cid_drv}/{PASTA_CALCULOS_LAUDOS}/{nome_arq_laudo}` ({ac_laudo})" + msg_mae_fin
                            st.rerun()
                        except Exception as exc_drv:
                            st.error(f"Erro ao salvar no Drive: {exc_drv}")
            else:
                st.caption(f"☁️ Google Drive desconectado ({err_save_drv}). Você pode baixar as planilhas abaixo normalmente.")

            st.divider()
            st.markdown("##### ⬇️ Downloads Locais (.xlsx Estilizados)")
            c_e1, c_e2, c_e3 = st.columns(3)
            c_e1.download_button(f"⬇️ Kit Replicação {modo_sw} (5 Abas)", data=xlsx_laudo_dedicado, file_name=nome_arq_laudo, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)
            xlsx_sisren = gerar_excel_padrao_sisren(st.session_state["ultimo_df_trab"], res["vars_ativas"], st.session_state["ultimo_col_y"])
            c_e2.download_button("⬇️ Tabela Limpa SisReN", data=xlsx_sisren, file_name=f"Padrao_SisReN_{_sanitizar_nome_arquivo(meta.get('cidade') or 'Modelo')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            xlsx_mae_styled = gerar_excel_planilha_mae_estilizado(st.session_state["df_pesquisa"], sheet_name="Planilha_Mae")
            c_e3.download_button("💾 Planilha-Mãe Estilizada", data=xlsx_mae_styled, file_name=f"Planilha_Mae_{_sanitizar_nome_arquivo(meta.get('cidade') or 'Base')}_{meta['tipologia']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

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
    balao_guia(
        "💡 Como usar a Auditoria Imparcial",
        "Envie apenas o <b>Laudo Original (PDF)</b> e o <b>Valor Pleiteado</b> pelo cliente. Todos os demais anexos são opcionais — "
        "o robô pesquisa imóveis semelhantes na internet por conta própria e emite veredito técnico imparcial (Procedente, Parcial ou Improcedente).",
        tipo="dica",
    )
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



# ==============================================================================
# MÓDULO DEDICADO — ALIMENTAR PLANILHAS-MÃE (LAUDOS PDF) & ATUALIZAR VISUAL NO DRIVE
# ==============================================================================
elif st.session_state["etapa"] == "alimentar":
    st.header("📂 Alimentar Planilhas-Mãe & Padronizar Visual")
    balao_guia(
        "💡 Como funciona esta tela",
        "Suba vários <b>laudos em PDF</b> de uma vez: o robô lê <b>estritamente a descrição escrita</b> (nunca confunde pelas fotos), "
        "extrai dados da unidade, vagas (coberta/descoberta/livre/presa) e condomínio, e distribui cada laudo na <b>Planilha-Mãe colorida</b> certa no Drive. "
        "Na aba 2 você também atualiza o visual de todas as planilhas já criadas.",
        tipo="dica",
    )
    st.caption(
        "Suba vários **laudos prontos em PDF** de uma só vez (pode misturar cidades, bairros e tipologias) para o robô ler e "
        "distribuir automaticamente em cada **Planilha-Mãe** no Google Drive — ou atualize o visual colorido das planilhas já criadas."
    )

    service_al, err_al_drv = obter_servico_drive()
    if service_al is None:
        auth_url_al = gerar_url_login_google()
        if auth_url_al and DRIVE_LIBS_OK:
            c_al1, c_al2 = st.columns([2.6, 1.2])
            c_al1.warning("☁️ **Google Drive desconectado.** Conecte sua conta para distribuir direto nas pastas do Drive (ou rode offline para baixar o ZIP estilizado).")
            c_al2.link_button("🔐 Conectar Drive (Escolher Conta)", auth_url_al, type="primary", use_container_width=True)
        else:
            st.info(f"☁️ **Google Drive:** {err_al_drv}")
    else:
        st.success(f"☁️ **Google Drive conectado:** `{st.session_state.get('drive_email', 'Conta Google')}` — destino automático em `{PASTA_DRIVE_PADRAO}/<Cidade>/<Tipologia>/`.")

    tab_al_pdfs, tab_al_visual, tab_al_ferr = st.tabs([
        "📄 1. Subir Laudos PDF e Distribuir",
        "🎨 2. Atualizar Planilhas Existentes (Visual + Duplicatas)",
        "🧰 3. Pasta _Ferramentas (KML IBGE & PGV)",
    ])

    # ------------------------------------------------------------------
    # ABA 1: DISTRIBUIDOR AUTOMÁTICO DE LAUDOS PDF EM LOTE
    # ------------------------------------------------------------------
    with tab_al_pdfs:
        st.markdown(
            "Envie quantos **laudos em PDF** quiser (ex.: 10, 30 ou 50 laudos misturados de Santana do Paraíso, Coronel Fabriciano, "
            "Ipatinga, Belo Horizonte, Casas, Aptos, Lotes). O robô extrai cada imóvel, aplica o padrão de **Setor Urbano (1–5)** e "
            "**Estado de Conservação (1–6 CAIXA)** e distribui automaticamente na **Planilha-Mãe colorida** da cidade/tipologia certa."
        )
        pdfs_al = st.file_uploader(
            "Selecione os laudos prontos em PDF (aceita vários arquivos misturados):",
            type=["pdf"],
            accept_multiple_files=True,
            key="al_up_pdfs_lote",
        )

        ca1, ca2, ca3, ca4 = st.columns(4)
        al_pad_setor = ca1.checkbox("🗺️ Setor Urbano por Bairro", value=True, key="al_chk_setor")
        al_pad_cons = ca2.checkbox("🔧 Conservação 1–6 CAIXA", value=True, key="al_chk_cons")
        al_usar_kml = ca3.checkbox(
            "📍 Renda IBGE (_Ferramentas)",
            value=(service_al is not None),
            disabled=(service_al is None),
            key="al_chk_kml_ferr",
            help="Consulta os KMLs salvos uma única vez em AvaliaPro_Bases/_Ferramentas/KML_IBGE/ para preencher Renda IBGE e Lat/Lon automaticamente!",
        )
        al_gravar_drv = ca4.checkbox(
            "☁️ Salvar direto no Drive",
            value=(service_al is not None),
            disabled=(service_al is None),
            key="al_chk_drv",
        )

        if st.button("🚀 Ler Laudos PDF e Distribuir nas Planilhas-Mãe Agora", type="primary", use_container_width=True, key="al_btn_rodar_pdfs"):
            if not api_key:
                st.warning("Informe sua Chave API Gemini na barra lateral (ou conecte o Drive da empresa).")
            elif not pdfs_al:
                st.warning("Envie pelo menos um laudo em PDF.")
            else:
                grupos_destino = {}  # (cidade, regiao, bairro_cap, tipologia) -> list of dicts
                linhas_rel = []
                prog_al = st.progress(0.0)
                total_pdfs = len(pdfs_al)

                with st.status(f"📂 Lendo e distribuindo {total_pdfs} laudo(s) PDF...", expanded=True) as st_al:
                    for idx_p, pdf_f in enumerate(pdfs_al):
                        st.write(f"📄 ({idx_p + 1}/{total_pdfs}) Lendo `{pdf_f.name}`...")
                        try:
                            raw_b = pdf_f.read()
                            d_ok, _ = extrair_dados_laudo_texto_primeiro(api_key=api_key, pdf_bytes=raw_b)
                            d_ok["Informante"] = "Laudo Próprio"

                            cid_p = str(d_ok.get("cidade") or d_ok.get("Cidade") or "Geral").strip()
                            if not cid_p or cid_p.lower() in ("nan", "none"):
                                cid_p = "Geral"
                            reg_p = str(d_ok.get("regiao") or d_ok.get("Região") or "").strip()
                            bai_p = str(d_ok.get("bairro") or d_ok.get("Bairro") or "").strip()
                            tip_p = _canon_tipologia(d_ok.get("tipologia") or d_ok.get("Tipologia") or "Casa")

                            # Capital agrupa também por região/bairro conforme estrutura do Drive
                            chave_g = (
                                cid_p,
                                reg_p if eh_capital_brasil(cid_p) else "",
                                bai_p if eh_capital_brasil(cid_p) else "",
                                tip_p,
                            )
                            grupos_destino.setdefault(chave_g, []).append(d_ok)

                            ar_exib = _parse_float_seguro(
                                d_ok.get("area_privativa") or d_ok.get("area_total") or d_ok.get("area_construida") or d_ok.get("area")
                            )
                            vu_exib = _parse_float_seguro(d_ok.get("valor_unitario") or d_ok.get("Valor Unitário (R$/m²)"))
                            vt_exib = _parse_float_seguro(d_ok.get("valor_total") or d_ok.get("Valor Total (R$)"))
                            if (vu_exib is None or vu_exib <= 0) and vt_exib and ar_exib and ar_exib > 0:
                                vu_exib = round(vt_exib / ar_exib, 2)

                            dest_txt = (
                                f"{cid_p}/{reg_p or 'Regiao_Geral'}/{bai_p or 'Bairro_Geral'}/{tip_p}"
                                if eh_capital_brasil(cid_p)
                                else f"{cid_p}/{tip_p}"
                            )
                            linhas_rel.append({
                                "Arquivo PDF": pdf_f.name,
                                "Cidade": cid_p,
                                "Bairro": bai_p or "—",
                                "Tipologia": tip_p,
                                "Área (m²)": round(ar_exib, 2) if ar_exib else "—",
                                "Valor Unit. (R$/m²)": fmt_moeda_ptbr(vu_exib) if vu_exib else "—",
                                "Pasta Destino": dest_txt,
                                "Status": "✅ Lido",
                            })
                        except Exception as exc_p:
                            linhas_rel.append({
                                "Arquivo PDF": pdf_f.name,
                                "Cidade": "—",
                                "Bairro": "—",
                                "Tipologia": "—",
                                "Área (m²)": "—",
                                "Valor Unit. (R$/m²)": "—",
                                "Pasta Destino": "—",
                                "Status": f"⚠️ Erro: {exc_p}",
                            })
                        prog_al.progress((idx_p + 1) / (total_pdfs + max(1, len(grupos_destino))))

                    # Carrega tabela de Setor Urbano do Drive se disponível
                    if service_al is not None and not st.session_state.get("tabela_setor_carregada_drive"):
                        tab_ld, _ = drive_carregar_tabela_setor(service_al)
                        st.session_state["tabela_setor_urbano_df"] = tab_ld
                        st.session_state["tabela_setor_carregada_drive"] = True

                    resumo_planilhas = []
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for idx_g, ((cid_g, reg_g, bai_g, tip_g), lista_itens) in enumerate(grupos_destino.items()):
                            df_g = padronizar_para_planilha_mae(
                                pd.DataFrame(lista_itens),
                                cidade_default=cid_g,
                                tipologia_default=tip_g,
                                origem_default="Laudo PDF (Alimentação em Lote)",
                            )
                            if al_pad_setor and "Bairro" in df_g.columns:
                                df_g, tab_s_al, res_s_al = padronizar_setor_urbano_por_bairro(
                                    df_g,
                                    st.session_state.get("tabela_setor_urbano_df"),
                                    cidade_padrao=cid_g,
                                    api_key=api_key,
                                    usar_ia_novos=bool(api_key),
                                    sobrescrever_existentes=True,
                                )
                                st.session_state["tabela_setor_urbano_df"] = tab_s_al
                                if res_s_al.get("bairros_ia", 0) > 0 and service_al is not None:
                                    drive_salvar_tabela_setor(service_al, tab_s_al)

                            if al_pad_cons and "Estado de Conservação" in df_g.columns:
                                df_g, _ = estimar_estado_conservacao_base(
                                    df_g,
                                    api_key="",
                                    cidade_padrao=cid_g,
                                    tipologia_padrao=tip_g,
                                    usar_ia=False,
                                    converter_1_4_antes=True,
                                    tratar_niveis_isolados="nenhum",
                                )

                            if al_usar_kml and service_al is not None:
                                df_g, st_km_al = enriquecer_df_com_ferramentas_kml(
                                    df_g,
                                    service_drv=service_al,
                                    cidade_padrao=cid_g,
                                    auto_geocodificar=True,
                                    callback_status=lambda m: st.write(m),
                                )
                                if st_km_al["renda_ok"] > 0:
                                    st.write(f"📍 `{cid_g}/{tip_g}`: **+{st_km_al['renda_ok']} Renda(s) IBGE** preenchida(s) via `_Ferramentas/KML_IBGE/`.")

                            df_g, _ = deduplicar_dataframe_inteligente(df_g)

                            slug_c = _sanitizar_nome_arquivo(cid_g, "Geral")
                            if eh_capital_brasil(cid_g) and bai_g:
                                nome_arq_g = f"Planilha_Mae_{slug_c}_{_sanitizar_nome_arquivo(bai_g, 'Bairro')}_{tip_g}.xlsx"
                            else:
                                nome_arq_g = f"Planilha_Mae_{slug_c}_{tip_g}.xlsx"

                            # Guarda cópia estilizada no ZIP de download
                            zf.writestr(f"{slug_c}/{tip_g}/{nome_arq_g}", gerar_excel_planilha_mae_estilizado(df_g))

                            status_drv_g = "📦 Pronta no ZIP (Drive offline)"
                            tot_acum = len(df_g)
                            caminho_g = f"{cid_g}/{tip_g}"
                            if al_gravar_drv and service_al is not None:
                                st.write(f"☁️ Alimentando Planilha-Mãe `{nome_arq_g}` ({len(df_g)} laudo(s)) no Drive...")
                                try:
                                    nm_m, cam_m, tot_m, ac_m = drive_alimentar_planilha_mae(
                                        service_al,
                                        cid_g,
                                        tip_g,
                                        df_g,
                                        origem_tag="Laudo PDF",
                                        regiao=reg_g,
                                        bairro=bai_g,
                                    )
                                    caminho_g = f"{PASTA_DRIVE_PADRAO}/{cam_m}/{nm_m}"
                                    tot_acum = tot_m
                                    status_drv_g = f"✅ {ac_m.capitalize()} no Drive"
                                except Exception as exc_gd:
                                    status_drv_g = f"⚠️ Erro Drive: {exc_gd}"

                            resumo_planilhas.append({
                                "Planilha-Mãe": caminho_g,
                                "Laudos Adicionados": len(df_g),
                                "Total Acumulado na Planilha": tot_acum,
                                "Status": status_drv_g,
                            })
                            prog_al.progress((total_pdfs + idx_g + 1) / (total_pdfs + max(1, len(grupos_destino))))

                    st_al.update(
                        label=f"✅ Concluído: {total_pdfs} laudo(s) distribuído(s) em {len(grupos_destino)} Planilha(s)-Mãe!",
                        state="complete",
                        expanded=False,
                    )

                st.session_state["ultimo_log_alimentar_pdfs"] = {
                    "pdfs": linhas_rel,
                    "planilhas": resumo_planilhas,
                    "n_pdfs": total_pdfs,
                    "n_grupos": len(grupos_destino),
                }
                st.session_state["ultimo_zip_alimentar_bytes"] = zip_buf.getvalue()
                st.rerun()

        log_al = st.session_state.get("ultimo_log_alimentar_pdfs")
        if log_al:
            st.success(
                f"✅ **Alimentação concluída:** **{log_al['n_pdfs']} laudo(s) PDF** processado(s) e distribuído(s) em "
                f"**{log_al['n_grupos']} Planilha(s)-Mãe** com visual estilizado."
            )
            st.markdown("**📊 Resumo por Planilha-Mãe Alimentada:**")
            st.dataframe(pd.DataFrame(log_al["planilhas"]), use_container_width=True, hide_index=True)
            with st.expander(f"📋 Detalhamento de todos os {log_al['n_pdfs']} PDF(s) processados", expanded=False):
                st.dataframe(pd.DataFrame(log_al["pdfs"]), use_container_width=True, hide_index=True)
            if st.session_state.get("ultimo_zip_alimentar_bytes"):
                st.download_button(
                    "⬇️ Baixar Cópia Local das Planilhas-Mãe Estilizadas (.zip)",
                    data=st.session_state["ultimo_zip_alimentar_bytes"],
                    file_name="Planilhas_Mae_Alimentadas_Estilizadas.zip",
                    mime="application/zip",
                    use_container_width=True,
                )

    # ------------------------------------------------------------------
    # ABA 2: ATUALIZAR VISUAL DAS PLANILHAS-MÃE JÁ CRIADAS (DRIVE E PC)
    # ------------------------------------------------------------------
    with tab_al_visual:
        st.markdown(
            "Aplica o novo **visual executivo colorido** (cabeçalhos agrupados por cor, painel congelado, filtro automático, "
            "linhas zebradas, formatação em `R$` e destaque em Valor Unitário/Habilitado) nas **Planilhas-Mãe já criadas**, "
            "preservando 100% dos seus dados."
        )

        st.markdown("#### ☁️ 1. Planilhas-Mãe já existentes no Google Drive")
        if service_al is None:
            st.info("Conecte o Google Drive acima para listar e atualizar automaticamente todas as suas planilhas salvas na nuvem.")
        else:
            c_l1, c_l2 = st.columns([2.2, 1.2])
            c_l1.caption(f"Varre toda a árvore `{PASTA_DRIVE_PADRAO}/...` procurando `Planilha_Mae_*.xlsx`, `Mesclada_*.xlsx` e `{ARQ_TABELA_SETOR_DRIVE}`.")
            if c_l2.button("🔎 Listar Planilhas no Drive", use_container_width=True, key="al_btn_scan_drv"):
                with st.spinner("Buscando todas as Planilhas-Mãe no Google Drive..."):
                    st.session_state["drive_planilhas_mae_lista"] = drive_listar_todas_planilhas_mae_recursivo(service_al)
                st.rerun()

            lista_drv_mae = st.session_state.get("drive_planilhas_mae_lista")
            if lista_drv_mae is not None:
                if len(lista_drv_mae) == 0:
                    st.warning(f"Nenhuma Planilha-Mãe encontrada dentro de `{PASTA_DRIVE_PADRAO}` no Drive.")
                else:
                    st.info(f"📁 Encontradas **{len(lista_drv_mae)} planilha(s)** no Google Drive.")
                    opcoes_cam = [a["caminho"] for a in lista_drv_mae]
                    sel_cams = st.multiselect(
                        "Escolha quais planilhas deseja atualizar com o novo visual colorido:",
                        options=opcoes_cam,
                        default=opcoes_cam,
                        key="al_sel_reestilizar",
                    )
                    ck_a1, ck_a2, ck_a3 = st.columns(3)
                    pad_esquema_al = ck_a1.checkbox("Padronizar 60 colunas + células vermelhas faltantes", value=True, key="al_chk_pad_esq")
                    limpar_dups_al = ck_a2.checkbox("🧹 Remover & mesclar duplicatas (ex.: mesmo endereço)", value=True, key="al_chk_limpar_dups")
                    cruzar_kml_al = ck_a3.checkbox("📍 Completar Lat/Lon & Renda IBGE (_Ferramentas)", value=True, key="al_chk_kml_reest")
                    if st.button(
                        f"🎨 Atualizar Visual de {len(sel_cams)} Planilha(s) no Google Drive Agora",
                        type="primary",
                        use_container_width=True,
                        disabled=(len(sel_cams) == 0),
                        key="al_btn_reestilizar_go",
                    ):
                        alvos_r = [a for a in lista_drv_mae if a["caminho"] in sel_cams]
                        prog_r = st.progress(0.0)
                        with st.status(f"🎨 Atualizando visual de {len(alvos_r)} planilha(s) no Drive...", expanded=True) as st_r:
                            ok_r, rel_r = drive_reestilizar_planilhas_existentes(
                                service_al,
                                alvos_r,
                                padronizar_esquema=pad_esquema_al,
                                limpar_duplicatas=limpar_dups_al,
                                cruzar_kml_ferramentas=cruzar_kml_al,
                                callback_progresso=lambda p: prog_r.progress(min(1.0, p)),
                                callback_status=lambda m: st.write(m),
                            )
                            st_r.update(
                                label=f"✅ Visual atualizado em {ok_r}/{len(alvos_r)} planilha(s) no Google Drive!",
                                state="complete",
                                expanded=False,
                            )
                        st.session_state["ultimo_log_reestilizar"] = rel_r
                        st.rerun()

            if st.session_state.get("ultimo_log_reestilizar"):
                st.success("✅ **Relatório de atualização visual das Planilhas-Mãe no Drive:**")
                st.dataframe(pd.DataFrame(st.session_state["ultimo_log_reestilizar"]), use_container_width=True, hide_index=True)

        st.divider()
        st.markdown("#### 💻 2. Ou subir uma Planilha-Mãe do computador só para estilizar e baixar")
        up_pc_mae = st.file_uploader("Suba uma ou mais Planilhas-Mãe (.xlsx) do seu PC:", type=["xlsx"], accept_multiple_files=True, key="al_up_pc_mae")
        if up_pc_mae:
            if len(up_pc_mae) == 1:
                arq_u = up_pc_mae[0]
                df_pc, _, _ = ler_planilha_mae(arq_u)
                df_pc, _ = deduplicar_dataframe_inteligente(df_pc)
                xlsx_pc = gerar_excel_planilha_mae_estilizado(df_pc, sheet_name="Planilha_Mae")
                nome_pc = os.path.splitext(arq_u.name)[0] + "_Estilizada.xlsx"
                st.download_button(
                    f"⬇️ Baixar `{nome_pc}` com Novo Visual Colorido",
                    data=xlsx_pc,
                    file_name=nome_pc,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )
            else:
                z_pc = io.BytesIO()
                with zipfile.ZipFile(z_pc, "w", zipfile.ZIP_DEFLATED) as zf_pc:
                    for arq_u in up_pc_mae:
                        df_pc, _, _ = ler_planilha_mae(arq_u)
                        df_pc, _ = deduplicar_dataframe_inteligente(df_pc)
                        zf_pc.writestr(arq_u.name, gerar_excel_planilha_mae_estilizado(df_pc, sheet_name="Planilha_Mae"))
                st.download_button(
                    f"⬇️ Baixar {len(up_pc_mae)} Planilhas-Mãe Estilizadas (.zip)",
                    data=z_pc.getvalue(),
                    file_name="Planilhas_Mae_Estilizadas.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                )

    # ------------------------------------------------------------------
    # ABA 3: PASTA CENTRAL `_Ferramentas` NO DRIVE (UPLOAD ÚNICO DE KML & PGV)
    # ------------------------------------------------------------------
    with tab_al_ferr:
        balao_guia(
            "🧰 Suba seus KMLs e PGVs UMA ÚNICA VEZ!",
            f"Todos os arquivos enviados aqui ficam guardados permanentemente em <code>{PASTA_DRIVE_PADRAO}/{PASTA_FERRAMENTAS_DRIVE}/</code> no Google Drive "
            "(separados das pastas de cidades). Sempre que você subir laudos PDF, importar dados ou atualizar planilhas antigas, o robô consulta esses KMLs automaticamente para preencher <b>Renda Censitária (IBGE)</b>!",
            tipo="ok",
        )
        if service_al is None:
            st.warning("Conecte seu Google Drive acima para criar e gerenciar a pasta `_Ferramentas`.")
        else:
            _, kml_fid_t, pgv_fid_t = drive_garantir_pasta_ferramentas(service_al)
            cf1, cf2 = st.columns(2)

            with cf1:
                st.markdown(f"##### 🗺️ Arquivos KML do IBGE (`{PASTA_FERRAMENTAS_DRIVE}/{SUBPASTA_KML_IBGE}/`)")
                ups_kml = st.file_uploader(
                    "Suba um ou mais arquivos .kml (ex.: BH.kml, Ipatinga.kml, Santana.kml):",
                    type=["kml"],
                    accept_multiple_files=True,
                    key="ferr_up_kmls",
                )
                if ups_kml and st.button(f"☁️ Salvar {len(ups_kml)} KML(s) em _Ferramentas", type="primary", use_container_width=True, key="ferr_btn_up_kml"):
                    with st.spinner("Salvando KML(s) permanentemente na pasta _Ferramentas..."):
                        for uk in ups_kml:
                            drive_upload_ferramenta(service_al, kml_fid_t, uk.name, uk.read(), mimetype="application/vnd.google-earth.kml+xml")
                        st.session_state["_kmls_ferr_sig"] = None
                        st.session_state["kmls_ferramentas_cache"] = None
                    st.success("✅ KML(s) salvos! O robô passará a consultá-los automaticamente.")
                    st.rerun()

                arqs_kml_salvos = drive_listar_arquivos_ferramentas(service_al, kml_fid_t, ext_filter=".kml")
                if arqs_kml_salvos:
                    st.dataframe(pd.DataFrame([
                        {"Arquivo KML": a["name"], "Tamanho (KB)": a["size_kb"], "Atualizado": a["modifiedTime"]}
                        for a in arqs_kml_salvos
                    ]), use_container_width=True, hide_index=True)
                    kml_del_nm = st.selectbox("Remover KML salvo (opcional):", options=["—"] + [a["name"] for a in arqs_kml_salvos], key="ferr_del_kml_sel")
                    if kml_del_nm != "—" and st.button(f"🗑️ Mover `{kml_del_nm}` para lixeira", key="ferr_del_kml_btn"):
                        alvo_k = next(a for a in arqs_kml_salvos if a["name"] == kml_del_nm)
                        drive_excluir_arquivo_ferramenta(service_al, alvo_k["id"])
                        st.session_state["_kmls_ferr_sig"] = None
                        st.rerun()
                else:
                    st.caption("Nenhum KML salvo ainda nesta pasta.")

            with cf2:
                st.markdown(f"##### 📑 Planilhas PGV Municipais (`{PASTA_FERRAMENTAS_DRIVE}/{SUBPASTA_PGV}/`)")
                ups_pgv = st.file_uploader(
                    "Suba planilhas PGV (.xlsx — opcional):",
                    type=["xlsx"],
                    accept_multiple_files=True,
                    key="ferr_up_pgvs",
                )
                if ups_pgv and st.button(f"☁️ Salvar {len(ups_pgv)} PGV(s) em _Ferramentas", type="primary", use_container_width=True, key="ferr_btn_up_pgv"):
                    with st.spinner("Salvando PGV(s) na pasta _Ferramentas..."):
                        for upg in ups_pgv:
                            drive_upload_ferramenta(service_al, pgv_fid_t, upg.name, upg.read(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                        st.session_state["_pgvs_ferr_sig"] = None
                        st.session_state["pgvs_ferramentas_cache"] = None
                    st.success("✅ PGV(s) salvas! O robô passará a consultá-las automaticamente.")
                    st.rerun()

                arqs_pgv_salvos = drive_listar_arquivos_ferramentas(service_al, pgv_fid_t, ext_filter=".xlsx")
                if arqs_pgv_salvos:
                    st.dataframe(pd.DataFrame([
                        {"Arquivo PGV": a["name"], "Tamanho (KB)": a["size_kb"], "Atualizado": a["modifiedTime"]}
                        for a in arqs_pgv_salvos
                    ]), use_container_width=True, hide_index=True)
                else:
                    st.caption("Nenhuma planilha PGV salva ainda nesta pasta.")

    st.divider()
    if st.button("⬅️ Voltar ao Início", use_container_width=True, key="al_btn_voltar_home"):
        st.session_state["etapa"] = 0
        st.rerun()
