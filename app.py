"""
app.py — AvaliaPro v2.0 • Fluxo Guiado NBR 14.653 (SisReN / SisDEA)
Interface passo a passo intuitiva para Engenharia de Avaliações (CAIXA).
"""
import io
import os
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
    "UF", "CEP", "TIPOLOGIA", "LATITUDE", "LONGITUDE", "VALOR TOTAL", "VALOR UNIT",
    "DATA", "CD_SETOR",
)

# Planilha-Mãe Padrão Universal (SisReN + SisDEA Web + Variáveis Fixas e Coringas CAIXA/NBR)
COLUNAS_PLANILHA_MAE_PADRAO = [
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
]

COLUNAS_TEXTO_MAE = {
    "Endereço", "Complemento", "Bairro", "Cidade", "UF", "CEP",
    "Informante", "Telefone", "Link_Anuncio", "Tipologia", "Data_Coleta", "Origem_Dado",
}

# Mapeamento inteligente de sinônimos (Excel antigo, SisReN, SisDEA Web, Gemini IA) -> Coluna Canônica
SINONIMOS_PLANILHA_MAE = {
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
    "Setor Urbano": ["setor urbano", "setor_urbano", "setor", "localizacao_setor"],
    "Renda Censitária (IBGE)": ["renda censitária (ibge)", "renda censitaria", "renda ibge", "renda_media", "renda"],
    "PGV Prefeitura": ["pgv prefeitura", "pgv", "valor venal", "planta generica"],
    "Distância ao Polo (m)": ["distância ao polo (m)", "distancia ao polo", "dist_polo", "distancia polo"],
    "Localização / Vocação": ["localização / vocação", "localizacao", "localização", "vocacao", "vocação"],
    "Infraestrutura Urbana": ["infraestrutura urbana", "infraestrutura", "infra urbana"],
    "Área Privativa (m²)": ["área privativa (m²)", "area privativa", "área privativa", "area_privativa", "area util", "área útil"],
    "Área Total (m²)": ["área total (m²)", "area total", "área total", "area_total", "area construida", "área construída", "area_construida", "area"],
    "Área Terreno (m²)": ["área terreno (m²)", "area terreno", "área terreno", "area_terreno", "area lote", "área do terreno", "terreno"],
    "Testada / Frente (m)": ["testada / frente (m)", "testada", "frente", "frente (m)"],
    "Topografia": ["topografia", "relevo", "perfil terreno"],
    "Situação na Quadra": ["situação na quadra", "situacao na quadra", "esquina", "situacao quadra"],
    "Relação Terreno/Construção": ["relação terreno/construção", "relacao terreno/construcao", "relacao_terreno", "terreno/construcao", "indice terreno"],
    "Padrão de Acabamento": ["padrão de acabamento", "padrao de acabamento", "padrao_acabamento", "padrao", "padrão", "acabamento"],
    "Estado de Conservação": ["estado de conservação", "estado de conservacao", "estado_conservacao", "conservacao", "conservação", "foc"],
    "Idade Aparente": ["idade aparente", "idade_aparente", "idade"],
    "Nº de Pavimentos": ["nº de pavimentos", "numero de pavimentos", "pavimentos", "qtd pavimentos"],
    "Andar": ["andar", "pavimento"],
    "Elevador": ["elevador", "possui elevador", "tem elevador"],
    "Andar_Sem_Elevador": ["andar_sem_elevador", "andar sem elevador"],
    "Andar_Com_Elevador": ["andar_com_elevador", "andar com elevador"],
    "Dormitórios": ["dormitórios", "dormitorios", "quartos", "qtd quartos", "dorms"],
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
    "Valor Unitário (R$/m²)": ["valor unitário (r$/m²)", "valor unitario", "valor_unitario", "vu", "r$/m2", "r$/m²"],
    "Origem_Dado": ["origem_dado", "origem", "origem dado"],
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
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    modelo = "gemini-3.5-flash-lite"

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

    usou_web = True
    aviso_web = ""
    try:
        cfg = types.GenerateContentConfig(
            tools=[types.Tool(google_search=types.GoogleSearch())],
            temperature=0.2,
        )
        resp = client.models.generate_content(model=modelo, contents=conteudos, config=cfg)
    except Exception as exc_search:
        usou_web = False
        aviso_web = f"Busca Google Search indisponível nesta chave ({exc_search}); análise executada com os documentos enviados."
        resp = client.models.generate_content(
            model=modelo,
            contents=conteudos,
            config=types.GenerateContentConfig(temperature=0.2),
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
    return re.sub(r"\s+", " ", s.lower().strip())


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
        df_out[c] = np.nan if c not in COLUNAS_TEXTO_MAE else ""

    extras = []
    for col_orig in df.columns:
        cn = _norm_colname(col_orig)
        canon = rev_map.get(cn)
        if canon is None:
            # Tentativa por substring controlada para casos como "Valor Unitário (R$/m²)"
            for k_syn, k_can in rev_map.items():
                if len(k_syn) >= 5 and k_syn in cn:
                    canon = k_can
                    break
        if canon is not None:
            serie_orig = df[col_orig]
            if canon in COLUNAS_TEXTO_MAE:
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
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    modelo = "gemini-3.5-flash-lite"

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

    usou_web = True
    aviso_web = ""
    try:
        cfg = types.GenerateContentConfig(
            tools=[types.Tool(google_search=types.GoogleSearch())],
            temperature=0.15,
        )
        resp = client.models.generate_content(model=modelo, contents=prompt_busca, config=cfg)
    except Exception as exc_s:
        usou_web = False
        aviso_web = f"Busca Google Search indisponível nesta chave ({exc_s})."
        return pd.DataFrame(columns=COLUNAS_PLANILHA_MAE_PADRAO), [], usou_web, aviso_web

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


def enriquecer_planilha_mae_web(
    api_key,
    df_base,
    cidade_padrao="",
    tipologia_padrao="",
    colunas_alvo=None,
    max_linhas=25,
    callback_progresso=None,
):
    """
    Cruza dados na internet (Gemini + Google Search Grounding) para tentar completar
    células vazias da Planilha-Mãe Padrão sem nunca sobrescrever dados já preenchidos pelo avaliador.
    """
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    modelo = "gemini-3.5-flash-lite"

    df = padronizar_para_planilha_mae(df_base, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    if not colunas_alvo:
        colunas_alvo = [
            "CEP", "Latitude", "Longitude", "Setor Urbano", "Renda Censitária (IBGE)",
            "Infraestrutura Urbana", "Localização / Vocação", "Área Privativa (m²)",
            "Área Total (m²)", "Área Terreno (m²)", "Testada / Frente (m)", "Topografia",
            "Situação na Quadra", "Padrão de Acabamento", "Estado de Conservação",
            "Idade Aparente", "Nº de Pavimentos", "Andar", "Elevador", "Dormitórios",
            "Suítes", "Banheiros", "Total Geral de Vagas", "Varanda", "Infra Lazer",
            "Piscina / Área Gourmet", "Condomínio (R$/mês)", "IPTU Anual (R$)", "Oferta/Transação",
        ]

    # Seleciona linhas que possuem endereço ou link e têm células faltantes nas colunas alvo
    indices_para_buscar = []
    for idx, row in df.iterrows():
        tem_ref = any(
            str(row.get(c, "")).strip() not in ("", "nan", "None")
            for c in ("Endereço", "Link_Anuncio", "Bairro")
        )
        if not tem_ref:
            continue
        faltam = []
        for ca in colunas_alvo:
            if ca in df.columns:
                val = row[ca]
                vazio = (pd.isna(val)) or (str(val).strip() in ("", "nan", "None"))
                if vazio:
                    faltam.append(ca)
        if faltam:
            indices_para_buscar.append((idx, faltam))

    indices_para_buscar = indices_para_buscar[:max_linhas]
    if not indices_para_buscar:
        return df, 0, "Nenhuma célula faltante com endereço/bairro para pesquisar."

    lote_tam = 5
    celulas_preenchidas = 0
    usou_web_ok = True
    total_lotes = (len(indices_para_buscar) + lote_tam - 1) // lote_tam

    for b_idx in range(total_lotes):
        lote = indices_para_buscar[b_idx * lote_tam : (b_idx + 1) * lote_tam]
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
                "link": str(row.get("Link_Anuncio", "")),
                "valor_total": None if pd.isna(row.get("Valor Total (R$)")) else float(row.get("Valor Total (R$)")),
                "valor_unitario": None if pd.isna(row.get("Valor Unitário (R$/m²)")) else float(row.get("Valor Unitário (R$/m²)")),
                "campos_faltantes": faltam,
            })

        prompt_enriq = f"""
Você é um Engenheiro de Avaliações (ABNT NBR 14.653-2, SisReN e SisDEA Web).
Use a busca na internet (Google Search) para cruzar informações reais (anúncios de imobiliárias, portais ZAP/VivaReal/OLX, CEP/Correios, localização/coordenadas aproximadas da rua, dados de bairro/IBGE) e completar APENAS os `campos_faltantes` dos imóveis abaixo quando houver evidência razoável.

REGRAS ESTRITAS:
1. Se NÃO encontrar informação confiável para um campo, devolva `null` nesse campo (NUNCA invente valores absurdos).
2. Respeite rigorosamente as escalas numéricas oficiais:
   - `Padrão de Acabamento`: 1 a 7 (1=Mínimo, 2=Baixo, 3=Normal/Baixo, 4=Normal, 5=Normal/Alto, 6=Alto, 7=Luxo)
   - `Estado de Conservação`: 1 a 6 (1=Demolição, 2=Ruim, 3=Reparos Imp., 4=Reparos Simples, 5=Bom, 6=Novo/Reformado)
   - `Setor Urbano`, `Localização / Vocação`, `Infraestrutura Urbana`: 1 a 5 (1=Baixo, 3=Médio Consolidado, 5=Alto Padrão)
   - `Topografia`: 1=Aclive/Declive acentuado, 2=Leve, 3=Plano
   - `Situação na Quadra`: 1=Meio de quadra, 2=Esquina
   - `Elevador`, `Piscina / Área Gourmet`, `Oferta/Transação`: 0 ou 1 (Oferta=0, Transação=1)
   - `Varanda`: 0=Sem, 1=Comum, 2=Gourmet | `Infra Lazer`: 1=Sem, 2=Básica, 3=Básica+Piscina
3. Retorne SOMENTE um bloco JSON válido delimitado por ```json e ``` no formato:
```json
{{
  "resultados": [
    {{
      "linha_id": 0,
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

IMÓVEIS PARA CRUZAR NA INTERNET:
{json.dumps(itens_prompt, ensure_ascii=False, indent=2)}
"""
        try:
            cfg = types.GenerateContentConfig(
                tools=[types.Tool(google_search=types.GoogleSearch())],
                temperature=0.1,
            )
            resp = client.models.generate_content(model=modelo, contents=prompt_enriq, config=cfg)
        except Exception:
            usou_web_ok = False
            resp = client.models.generate_content(
                model=modelo,
                contents=prompt_enriq,
                config=types.GenerateContentConfig(temperature=0.1),
            )

        dados_lote = _extrair_json_bloco(getattr(resp, "text", "") or "")
        for item_res in (dados_lote.get("resultados") or []):
            lid = item_res.get("linha_id")
            campos_novos = item_res.get("campos") or {}
            if lid is None or lid not in df.index:
                continue
            for col_c, val_c in campos_novos.items():
                if col_c not in df.columns or val_c is None:
                    continue
                val_atual = df.at[lid, col_c]
                esta_vazio = pd.isna(val_atual) or (str(val_atual).strip() in ("", "nan", "None"))
                if not esta_vazio:
                    continue  # Nunca sobrescreve dado informado pelo avaliador
                if col_c in COLUNAS_TEXTO_MAE:
                    txt_v = str(val_c).strip()
                    if txt_v and txt_v.lower() not in ("null", "none", "n/d"):
                        df.at[lid, col_c] = txt_v
                        celulas_preenchidas += 1
                else:
                    try:
                        num_v = float(str(val_c).replace(",", "."))
                        df.at[lid, col_c] = num_v
                        celulas_preenchidas += 1
                    except Exception:
                        pass

        if callback_progresso:
            callback_progresso((b_idx + 1) / total_lotes)

    # Recalcula campos deriváveis após preenchimento web
    df = padronizar_para_planilha_mae(df, cidade_default=cidade_padrao, tipologia_default=tipologia_padrao)
    status_msg = (
        f"Varredura web concluída em {len(indices_para_buscar)} amostra(s): **{celulas_preenchidas} célula(s)** completada(s) sem alterar seus dados originais."
        + ("" if usou_web_ok else " (Aviso: Google Search indisponível na chave; usadas estimativas de referência.)")
    )
    return df, celulas_preenchidas, status_msg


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
    df = padronizar_para_planilha_mae(df)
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


def _tipo_variavel_sisren_dea(nome_var):
    """Classifica a variável para orientar o cadastro no SisReN / SisDEA."""
    up = str(nome_var or "").upper()
    if any(k in up for k in ("ELEVADOR", "OFERTA", "TRANSA", "PISCINA", "GOURMET", "ESQUINA", "SITUA")):
        return "Dicotômica (0/1)"
    if any(k in up for k in ("PADR", "CONSERV", "SETOR", "LOCALIZA", "VOCA", "INFRA", "VARANDA", "LAZER", "TOPOGRAF", "SOLAR", "VISTA")):
        return "Código Alocado"
    return "Quantitativa"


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
            if idx_row not in idx_trab_set:
                rec["Motivo_Status"] = "Desabilitado — Fora do filtro de bairro"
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

        # Identifica coluna de status se existir
        col_status_idx = None
        for col_idx in range(1, ws.max_column + 1):
            if str(ws.cell(row=1, column=col_idx).value or "").strip() == "Status_SisReN_SisDEA":
                col_status_idx = col_idx
                break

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
    secret_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input(
        "🔑 Chave API Gemini",
        value=secret_key or os.environ.get("GEMINI_API_KEY", ""),
        type="password",
        help="Usada para ler rascunhos em PDF, fotos e anúncios. Os cálculos estatísticos rodam em Python puro.",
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
                    ft_list = [(f.read(), f.type) for f in (fotos_av or [])]
                    dados_ia = extrair_imovel_de_pdf_e_fotos(
                        api_key=api_key,
                        pdf_bytes=pdf_av.read() if pdf_av else None,
                        fotos_bytes=ft_list,
                    )
                    st.session_state["dados_rascunho_ia"] = dados_ia or {}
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
        meta["area_principal"] = c4.number_input("Área Principal (m²)", min_value=1.0, value=float(meta["area_principal"]), step=1.0)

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
            auth_url = gerar_url_login_google()
            if auth_url and DRIVE_LIBS_OK:
                st.info(
                    "☁️ **Escolha em qual conta Google (Empresa, Pessoal ou Escola) você quer criar/abrir a pasta `AvaliaPro_Bases`:**"
                )
                st.link_button(
                    "🔐 Conectar Google Drive (Escolher Conta)",
                    auth_url,
                    type="primary",
                    use_container_width=True,
                )
            else:
                st.info(
                    f"☁️ **Integração automática com Google Drive (pasta `{PASTA_DRIVE_PADRAO}`):** {err_drive}\n\n"
                    "Enquanto não conecta o Drive nos Secrets, você pode usar normalmente as abas **Subir Excel (.xlsx)** ou **Colar do SisReN** ao lado."
                )
                with st.expander("Como ativar o Login com Escolha de Conta no AvaliaPro (1 vez só)"):
                    st.markdown(
                        """
                        1. Suba o `requirements.txt` atualizado no GitHub (com `google-api-python-client` e `google-auth`).
                        2. No Google Cloud (**console.cloud.google.com**), ative a **Google Drive API**, configure a **Tela de permissão OAuth** (Externo + adicione seu e-mail e o do seu sócio em Usuários de teste) e crie um **ID do cliente OAuth (Aplicativo da Web)** com URI de redirecionamento `https://avaliapro.streamlit.app/`.
                        3. Nos **Secrets** do Streamlit Cloud, adicione `GOOGLE_CLIENT_ID` e `GOOGLE_CLIENT_SECRET`.
                        """
                    )
        else:
            _, cidade_id, _, nome_cidade_drv = drive_garantir_arvore_cidade(
                service,
                meta.get("cidade") or "Geral",
                tipologia=meta.get("tipologia") or "Casa",
                regiao=meta.get("regiao") or "",
                bairro=meta.get("bairro") or "",
            )
            st.caption(f"📁 Pasta ativa no Drive: **`{PASTA_DRIVE_PADRAO}/{nome_cidade_drv}`** (subpasta `{PASTA_CALCULOS_LAUDOS}` criada automaticamente)")
            arquivos_drive = drive_listar_planilhas(service, cidade_id)
            if not arquivos_drive:
                st.warning(
                    f"A pasta **`{nome_cidade_drv}`** ainda não tem nenhuma Planilha-Mãe salva. "
                    "Assim que você subir um Excel, colar do SisReN, importar laudos PDF ou adicionar anúncios nas abas ao lado, o robô cria e alimenta a Planilha-Mãe aqui automaticamente."
                )
            else:
                tip_busca = (meta.get("tipologia") or "").strip().lower()
                sugerido_idx = 0
                for i, arq in enumerate(arquivos_drive):
                    if tip_busca and tip_busca in arq["name"].lower():
                        sugerido_idx = i
                        break
                nomes_arq = [a["name"] for a in arquivos_drive]
                escolha_drive = st.selectbox(f"Planilhas-Mãe em `{nome_cidade_drv}`:", nomes_arq, index=sugerido_idx)
                if st.button("📥 Carregar Planilha-Mãe do Drive", type="primary"):
                    arq_sel = next(a for a in arquivos_drive if a["name"] == escolha_drive)
                    with st.spinner(f"Baixando {escolha_drive} do Google Drive..."):
                        buf_d = drive_baixar_bytes(service, arq_sel["id"])
                        df_d, _, aba_d = ler_planilha_mae(buf_d, sheet_name=meta["tipologia"])
                        st.session_state["df_pesquisa"] = df_d
                        st.session_state["origem_pesquisa"] = f"Google Drive ({nome_cidade_drv}/{escolha_drive})"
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
                srv_auto, _ = obter_servico_drive()
                if srv_auto is not None:
                    try:
                        nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(srv_auto, meta.get("cidade") or "Geral", meta["tipologia"], df_x, origem_tag=f"Excel: {arq_xlsx.name}", regiao=meta.get("regiao") or "", bairro=meta.get("bairro") or "")
                        st.info(f"☁️ Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} automaticamente no Drive (**{tot_m}** amostras acumuladas).")
                    except Exception as e_drv:
                        st.warning(f"Aviso ao sincronizar Drive: {e_drv}")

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
                        df_raw = df_raw[~df_raw.iloc[:, 0].astype(str).str.contains(r"\*", regex=True, na=False)].reset_index(drop=True)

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
                    df_limpo = padronizar_para_planilha_mae(
                        df_limpo,
                        cidade_default=meta.get("cidade") or "",
                        tipologia_default=meta.get("tipologia") or "",
                        origem_default="SisReN",
                    )
                    st.session_state["df_pesquisa"] = df_limpo
                    st.session_state["origem_pesquisa"] = "Colagem direta do SisReN"
                    st.success(f"Tabela higienizada carregada com **{len(df_limpo)} amostras**!")
                    srv_auto, _ = obter_servico_drive()
                    if srv_auto is not None:
                        try:
                            nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(srv_auto, meta.get("cidade") or "Geral", meta["tipologia"], df_limpo, origem_tag="SisReN", regiao=meta.get("regiao") or "", bairro=meta.get("bairro") or "")
                            st.info(f"☁️ Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} automaticamente no Drive (**{tot_m}** amostras).")
                        except Exception as e_drv:
                            st.warning(f"Aviso ao sincronizar Drive: {e_drv}")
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
                df_lote = padronizar_para_planilha_mae(
                    pd.DataFrame(registros),
                    cidade_default=meta.get("cidade") or "",
                    tipologia_default=meta.get("tipologia") or "",
                    origem_default="Laudo PDF",
                )
                if st.session_state["df_pesquisa"] is not None:
                    st.session_state["df_pesquisa"] = mesclar_sem_duplicatas(
                        padronizar_para_planilha_mae(st.session_state["df_pesquisa"]), df_lote
                    )
                else:
                    st.session_state["df_pesquisa"] = df_lote
                st.session_state["origem_pesquisa"] = "Laudos PDF extraídos"
                st.success(f"{len(df_lote)} laudo(s) adicionado(s) à base!")
                srv_auto, _ = obter_servico_drive()
                if srv_auto is not None:
                    try:
                        nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(srv_auto, meta.get("cidade") or "Geral", meta["tipologia"], df_lote, origem_tag="Laudo PDF", regiao=meta.get("regiao") or "", bairro=meta.get("bairro") or "")
                        st.info(f"☁️ Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} automaticamente no Drive (**{tot_m}** amostras).")
                    except Exception as e_drv:
                        st.warning(f"Aviso ao sincronizar Drive: {e_drv}")

    # ------------------------------------------------------------------
    # BLOCO B E C: BUSCAR NOVOS DADOS + TENTAR COMPLETAR DADOS EXISTENTES
    # ------------------------------------------------------------------
    st.divider()
    col_acao1, col_acao2 = st.columns(2)

    with col_acao1:
        with st.expander("🔎 Buscar Novos Dados na Internet (Automático + Anúncios)", expanded=True):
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
                elif not str(meta.get("cidade") or "").strip():
                    st.warning("Informe ao menos a **Cidade** na Etapa 2 para o robô buscar imóveis na internet.")
                else:
                    local_lbl = " — ".join([x for x in [meta.get("bairro"), meta.get("cidade")] if str(x or "").strip()])
                    with st.status(f"🌐 Buscando novos dados na internet ({meta['tipologia']} em {local_lbl})...", expanded=True) as status_busca:
                        st.write(f"🔎 Varrendo portais (ZAP, VivaReal, OLX, Imovelweb) e imobiliárias locais para **{meta['tipologia']}** em **{local_lbl}**...")
                        df_web_novos, fontes_b, usou_w, aviso_w = buscar_novos_dados_web(
                            api_key=api_key,
                            cidade=meta.get("cidade") or "",
                            bairro=meta.get("bairro") or "",
                            tipologia=meta.get("tipologia") or "Casa",
                            area_ref=meta.get("area_principal") or 100.0,
                            qtd_desejada=qtd_busca_web,
                            regiao=meta.get("regiao") or "",
                        )
                        n_encontrados = len(df_web_novos)
                        if aviso_w:
                            st.warning(aviso_w)

                        if n_encontrados == 0:
                            status_busca.update(
                                label="⚠️ Nenhum anúncio novo completo encontrado nesta varredura.",
                                state="error",
                                expanded=True,
                            )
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
                            st.write(f"📦 **{n_encontrados} imóvel(is)** encontrado(s) na internet. Padronizando na Planilha-Mãe e verificando duplicatas...")
                            if st.session_state["df_pesquisa"] is not None and len(st.session_state["df_pesquisa"]) > 0:
                                df_antes = padronizar_para_planilha_mae(
                                    st.session_state["df_pesquisa"],
                                    cidade_default=meta.get("cidade") or "",
                                    tipologia_default=meta.get("tipologia") or "",
                                )
                                n_antes = len(df_antes)
                                df_depois = mesclar_sem_duplicatas(df_antes, df_web_novos)
                            else:
                                n_antes = 0
                                df_depois = df_web_novos.copy()

                            n_depois = len(df_depois)
                            n_integrados = max(0, n_depois - n_antes)
                            n_duplicados = max(0, n_encontrados - n_integrados)

                            st.session_state["df_pesquisa"] = df_depois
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
                                        meta.get("cidade") or "Geral",
                                        meta["tipologia"],
                                        df_web_novos,
                                        origem_tag="Busca Automática Web",
                                        regiao=meta.get("regiao") or "",
                                        bairro=meta.get("bairro") or "",
                                    )
                                    drive_msg_b = f"Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} no Drive (**{tot_m}** amostras)."
                                except Exception as e_drv:
                                    drive_msg_b = f"Aviso ao sincronizar Drive: {e_drv}"

                            st.write(
                                f"✅ **+{n_integrados} dado(s) novo(s) integraram a base!** "
                                f"({n_encontrados} encontrado(s) na web · {n_duplicados} já existia(m) na base · total agora: **{n_depois}** amostras)"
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
            st.markdown("**📋 2. Adicionar Anúncio Manualmente (Colar Texto/Link)**")
            termo_q = f"{meta['tipologia']} à venda {meta['bairro']} {meta['cidade']}".strip()
            q_url = urllib.parse.quote_plus(termo_q)
            st.markdown(
                f"**Atalhos de busca rápida para `{termo_q}`:**  \n"
                f"[🔍 Google](https://www.google.com/search?q={q_url}) · "
                f"[🏠 ZAP Imóveis](https://www.google.com/search?q=site:zapimoveis.com.br+{q_url}) · "
                f"[🏡 VivaReal](https://www.google.com/search?q=site:vivareal.com.br+{q_url}) · "
                f"[🟠 OLX](https://www.google.com/search?q=site:olx.com.br+{q_url})"
            )
            txt_an = st.text_area("Cole o texto/link de um anúncio encontrado:", height=95, key="wiz_an_txt")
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
                        nova_linha = padronizar_para_planilha_mae(
                            pd.DataFrame([dado]),
                            cidade_default=meta.get("cidade") or "",
                            tipologia_default=meta.get("tipologia") or "",
                            origem_default="Busca Web IA",
                        )
                        n_antes_m = len(st.session_state["df_pesquisa"]) if st.session_state["df_pesquisa"] is not None else 0
                        if st.session_state["df_pesquisa"] is not None:
                            st.session_state["df_pesquisa"] = mesclar_sem_duplicatas(
                                padronizar_para_planilha_mae(st.session_state["df_pesquisa"]), nova_linha
                            )
                        else:
                            st.session_state["df_pesquisa"] = nova_linha
                        n_depois_m = len(st.session_state["df_pesquisa"])
                        n_add_m = max(0, n_depois_m - n_antes_m)
                        if n_add_m > 0:
                            st.success(f"✅ **+{n_add_m} nova amostra** integrada à base (total agora: **{n_depois_m}**).")
                        else:
                            st.info("ℹ️ Este imóvel já constava na base (dados atualizados sem duplicar).")
                        srv_auto, _ = obter_servico_drive()
                        if srv_auto is not None:
                            try:
                                nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(srv_auto, meta.get("cidade") or "Geral", meta["tipologia"], nova_linha, origem_tag="Busca Web IA", regiao=meta.get("regiao") or "", bairro=meta.get("bairro") or "")
                                st.info(f"☁️ Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} automaticamente no Drive (**{tot_m}** amostras).")
                            except Exception as e_drv:
                                st.warning(f"Aviso ao sincronizar Drive: {e_drv}")

    with col_acao2:
        with st.expander("🧩 Completar Dados Faltantes (Internet + Planilha-Mãe Padrão + KML/PGV)", expanded=True):
            st.download_button(
                "📥 Baixar Modelo Vazio da Planilha-Mãe Padrão (49 colunas SisReN + SisDEA)",
                data=gerar_template_planilha_mae_bytes(),
                file_name="Planilha_Mae_Padrao_AvaliaPro.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            if st.session_state["df_pesquisa"] is None:
                st.info("Carregue uma base acima primeiro: o robô encaixa seus dados na **Planilha-Mãe Padrão** e tenta completar as lacunas na internet.")
            else:
                df_atual = padronizar_para_planilha_mae(
                    st.session_state["df_pesquisa"],
                    cidade_default=meta.get("cidade") or "",
                    tipologia_default=meta.get("tipologia") or "",
                )
                st.session_state["df_pesquisa"] = df_atual

                faltantes_dict = {}
                for c in COLUNAS_PLANILHA_MAE_PADRAO:
                    if c in COLUNAS_TEXTO_MAE:
                        n_v = int(df_atual[c].astype(str).str.strip().isin(["", "nan", "None"]).sum())
                    else:
                        n_v = int(pd.to_numeric(df_atual[c], errors="coerce").isna().sum())
                    if n_v > 0:
                        faltantes_dict[c] = n_v

                if faltantes_dict:
                    resumo_falt = ", ".join([f"**{k}** ({v})" for k, v in list(faltantes_dict.items())[:12]])
                    extra_cnt = f" e +{len(faltantes_dict) - 12} colunas" if len(faltantes_dict) > 12 else ""
                    st.caption(f"🔎 Lacunas detectadas na Planilha-Mãe Padrão: {resumo_falt}{extra_cnt}.")
                else:
                    st.success("Todas as colunas da Planilha-Mãe Padrão estão preenchidas!")

                st.markdown("**🌐 1. Cruzamento Automático na Internet (Google Search + IA)**")
                grupos_web = st.multiselect(
                    "Quais grupos de variáveis faltantes o robô deve buscar na internet?",
                    options=[
                        "Localização & Geo (CEP, Lat/Lon, Setor Urbano, Renda IBGE, Infra)",
                        "Dimensões & Terreno (Áreas, Testada, Topografia, Esquina)",
                        "Qualidade & Conforto (Padrão, Conservação, Idade, Elevador, Dorms, Vagas, Lazer, Varanda)",
                        "Custos & Mercado (Condomínio, IPTU, Oferta/Transação)",
                    ],
                    default=[
                        "Localização & Geo (CEP, Lat/Lon, Setor Urbano, Renda IBGE, Infra)",
                        "Dimensões & Terreno (Áreas, Testada, Topografia, Esquina)",
                        "Qualidade & Conforto (Padrão, Conservação, Idade, Elevador, Dorms, Vagas, Lazer, Varanda)",
                    ],
                    key="wiz_grupos_web",
                )
                max_am_web = st.slider("Máximo de amostras para cruzar agora:", min_value=5, max_value=50, value=min(20, max(5, len(df_atual))), step=5, key="wiz_max_web")

                if st.button("🌐 Cruzar na Internet e Completar Lacunas Agora", type="primary", use_container_width=True):
                    if not api_key:
                        st.warning("Informe sua Chave API Gemini na barra lateral esquerda.")
                    else:
                        mapa_grupos = {
                            "Localização & Geo (CEP, Lat/Lon, Setor Urbano, Renda IBGE, Infra)": [
                                "CEP", "Latitude", "Longitude", "Setor Urbano", "Renda Censitária (IBGE)",
                                "Localização / Vocação", "Infraestrutura Urbana",
                            ],
                            "Dimensões & Terreno (Áreas, Testada, Topografia, Esquina)": [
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
                        prog_web = st.progress(0.0)
                        with st.status("🌐 Buscando dados na internet para completar lacunas da Planilha-Mãe...", expanded=True) as status_enr:
                            st.write(f"🔎 Cruzando até **{max_am_web} amostra(s)** na internet (Google Search + IA)...")
                            df_enr, n_fill, msg_web = enriquecer_planilha_mae_web(
                                api_key=api_key,
                                df_base=df_atual,
                                cidade_padrao=meta.get("cidade") or "",
                                tipologia_padrao=meta.get("tipologia") or "",
                                colunas_alvo=cols_alvo_web,
                                max_linhas=max_am_web,
                                callback_progresso=lambda p: prog_web.progress(min(1.0, p)),
                            )
                            st.session_state["df_pesquisa"] = df_enr
                            msg_extra_drv = ""
                            srv_w, _ = obter_servico_drive()
                            if srv_w is not None and n_fill > 0:
                                try:
                                    st.write("☁️ Atualizando a Planilha-Mãe no Google Drive...")
                                    nm_m, nm_c, tot_m, ac_m = drive_alimentar_planilha_mae(
                                        srv_w, meta.get("cidade") or "Geral", meta["tipologia"], df_enr, origem_tag="Enriquecido Web", regiao=meta.get("regiao") or "", bairro=meta.get("bairro") or ""
                                    )
                                    msg_extra_drv = f" ☁️ Planilha-Mãe `{nm_c}/{nm_m}` {ac_m} no Drive (**{tot_m}** amostras)."
                                except Exception as e_drv:
                                    msg_extra_drv = f" (Aviso Drive: {e_drv})"
                            st.write(f"✅ {msg_web}{msg_extra_drv}")
                            status_enr.update(
                                label=f"✅ Enriquecimento web concluído: +{n_fill} célula(s) completada(s)!",
                                state="complete",
                                expanded=True,
                            )
                            st.session_state["ultimo_log_enriq_web"] = f"{msg_web}{msg_extra_drv}"
                        st.rerun()

                st.divider()
                st.markdown("**🗺️ 2. Cruzamento Geográfico Local (KML IBGE, PGV, Distância ao Polo)**")
                arq_kml = st.file_uploader("KML do IBGE da cidade (.kml — opcional)", type=["kml"], key="wiz_kml")
                arq_pgv = st.file_uploader("Planilha PGV Municipal (.xlsx — opcional)", type=["xlsx"], key="wiz_pgv")
                cp1, cp2 = st.columns(2)
                polo_lat = cp1.number_input("Latitude Polo (opcional)", value=-19.932000, format="%.6f", key="wiz_plat")
                polo_lon = cp2.number_input("Longitude Polo (opcional)", value=-43.938000, format="%.6f", key="wiz_plon")

                if st.button("⚡ Enriquecer com KML / PGV / Polo", use_container_width=True):
                    df_e = df_atual.copy()
                    setores = None
                    if arq_kml:
                        setores, fmt = carregar_kml_ibge(arq_kml)
                        st.caption(f"KML carregado: {len(setores)} setores ({fmt}).")
                    df_pgv = carregar_pgv_rio(arq_pgv) if arq_pgv else None

                    rendas, pgvs, dists = [], [], []
                    for _, row in df_e.iterrows():
                        lat = pd.to_numeric(row.get("Latitude"), errors="coerce")
                        lon = pd.to_numeric(row.get("Longitude"), errors="coerce")
                        if setores and pd.notna(lat) and pd.notna(lon):
                            s_hit = consultar_ponto_kml(float(lat), float(lon), setores)
                            rendas.append(s_hit["renda_media"] if s_hit else row.get("Renda Censitária (IBGE)"))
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

                    if setores:
                        df_e["Renda Censitária (IBGE)"] = rendas
                    if df_pgv is not None:
                        df_e["PGV Prefeitura"] = pgvs
                    df_e["Distância ao Polo (m)"] = dists

                    st.session_state["df_pesquisa"] = padronizar_para_planilha_mae(df_e)
                    st.success("Base enriquecida com KML / PGV / Polo!")
                    st.rerun()

    # ------------------------------------------------------------------
    # PAINEL PERSISTENTE: RESULTADO DA BUSCA / ENRIQUECIMENTO NA INTERNET
    # ------------------------------------------------------------------
    log_b = st.session_state.get("ultimo_log_busca_web")
    if log_b:
        st.divider()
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

    if st.session_state.get("ultimo_log_enriq_web"):
        st.success(f"🧩 **Enriquecimento na Internet:** {st.session_state['ultimo_log_enriq_web']}")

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
                st.session_state["calculo_salvo_drive"] = False
                st.session_state["info_salvamento_drive"] = ""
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

        # Salvamento automático no Google Drive (se conectado):
        # 1) Planilha exclusiva do laudo em AvaliaPro_Bases/<Cidade>/Calculos_Laudos/<Endereço>.xlsx
        # 2) Alimenta a Planilha-Mãe da cidade com a base usada + o próprio avaliando calculado
        service_save, _ = obter_servico_drive()
        if service_save is not None and not st.session_state.get("calculo_salvo_drive"):
            try:
                _, _, calculos_id, nome_cid_drv = drive_garantir_arvore_cidade(
                    service_save,
                    meta.get("cidade") or "Geral",
                    tipologia=meta.get("tipologia") or "Casa",
                    regiao=meta.get("regiao") or "",
                    bairro=meta.get("bairro") or "",
                )
                _, ac_laudo = drive_salvar_bytes(service_save, calculos_id, nome_arq_laudo, xlsx_laudo_dedicado)

                # Monta linha do imóvel avaliado para alimentar também a Planilha-Mãe
                df_feed = st.session_state["df_pesquisa"].copy()
                if av_p and meta.get("endereco"):
                    linha_av = {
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
                st.session_state["calculo_salvo_drive"] = True
                st.session_state["info_salvamento_drive"] = (
                    f"☁️ **Salvo automaticamente no Google Drive:**  \n"
                    f"• Planilha do laudo: `{PASTA_DRIVE_PADRAO}/{nome_cid_drv}/{PASTA_CALCULOS_LAUDOS}/{nome_arq_laudo}` ({ac_laudo})  \n"
                    f"• Planilha-Mãe alimentada: `{PASTA_DRIVE_PADRAO}/{nome_cid_drv}/{nm_mae}` ({ac_mae} — **{tot_mae}** amostras)"
                )
            except Exception as exc_drv:
                st.warning(f"Não foi possível salvar automaticamente no Drive: {exc_drv}")

        if st.session_state.get("info_salvamento_drive"):
            st.success(st.session_state["info_salvamento_drive"])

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
