"""
integracao_ia.py
Camada de IA usando o SDK oficial google-genai para:
  1) Ler Laudo Rascunho (PDF) + Fotos do avaliando e estruturar em JSON
  2) Importar lote de Laudos Prontos (PDF) extraindo o imóvel principal avaliado
  3) Extrair dados de anúncios web aplicando regras de engenharia (trava de rua,
     elevador >4 pav. MG / >5 RJ, padrão 1-7 e conservação 1-6 via fotos)
"""
import json
import re
from google import genai
from google.genai import types


SCHEMA_IMOVEL_PROMPT = """
Retorne APENAS um JSON válido (sem markdown ```json) com as chaves abaixo (use null quando não for possível determinar):
{
  "cidade": "string",
  "uf": "MG ou RJ ou outra sigla",
  "zona": "Zona Sul / Zona Oeste / Zona Norte / Centro ou null",
  "bairro": "string",
  "tipologia": "Apto | Casa | Lote | Comercial",
  "endereco": "Nome da rua, número e nome do condomínio se houver (null se não houver nome da rua)",
  "oferta_transacao": 0 ou 1 (0=Oferta, 1=Transação/Laudo),
  "area_privativa_total": float,
  "area_privativa_coberta": float ou null,
  "area_privativa_descoberta": float ou null,
  "area_terreno": float ou null,
  "cobertura": 0 ou 1,
  "padrao_unidade": int 1 a 7 (1=Mínimo, 2=Baixo, 3=Normal/Baixo, 4=Normal, 5=Normal/Alto, 6=Alto, 7=Luxo),
  "padrao_predio": int 1 a 7,
  "conservacao_unidade": int 1 a 6 (1=Demolição, 2=Ruim, 3=Reparos Importantes, 4=Reparos Simples, 5=Bom, 6=Novo/Reformado),
  "conservacao_predio": int 1 a 6,
  "setor_urbano": int 1 a 5 (1=Baixo até 5=Alto Padrão),
  "dormitorios": int,
  "suites": int,
  "dorm_empregada": 0 ou 1,
  "vagas_total": int,
  "vagas_cobertas": int ou null,
  "vagas_descobertas": int ou null,
  "varanda": 0, 1 ou 2 (0=Sem, 1=Comum, 2=Gourmet),
  "andar": int (0=Térreo) ou null,
  "elevador": 0 ou 1 (Regra obrigatória: se prédio tiver >4 pavimentos em MG ou >5 pavimentos no RJ, marcar 1),
  "infra_lazer": 1, 2 ou 3 (1=Sem, 2=Básica, 3=Básica+Piscina),
  "vista_mar": 0 ou 1,
  "vista_panoramica": 0 ou 1,
  "idade_aparente": int (anos),
  "valor_total": float (valor avaliado ou preço de oferta),
  "data_referencia": "DD/MM/AAAA",
  "informante": "string (corretor/imobiliária ou número da OS/Laudo)",
  "telefone": "string ou null",
  "observacoes": "resumo técnico e justificativa de estimativas feitas pelas fotos ou texto"
}
"""


def _limpar_json(texto: str) -> dict:
    s = (texto or "").strip()
    s = re.sub(r"^```(?:json)?\s*", "", s)
    s = re.sub(r"\s*```$", "", s)
    return json.loads(s)


def extrair_imovel_de_pdf_e_fotos(
    api_key: str,
    pdf_bytes: bytes = None,
    fotos_bytes: list = None,
    texto_extra: str = "",
    modelo: str = "gemini-3.5-flash-lite",
) -> dict:
    """Envia PDF (laudo rascunho ou pronto) + fotos opcionais ao Gemini e retorna JSON estruturado."""
    client = genai.Client(api_key=api_key)
    partes = [
        "Você é um Engenheiro de Avaliações sênior especialista em ABNT NBR 14.653-2 e normas da CAIXA. "
        "Extraia os dados do IMÓVEL PRINCIPAL avaliado (ou anunciado). Use a visão computacional nas fotos "
        "(se enviadas) para estimar Padrão de Acabamento (1-7), Estado de Conservação (1-6), Varanda (0-2) e Idade Aparente. "
        + SCHEMA_IMOVEL_PROMPT
    ]
    if texto_extra:
        partes.append(f"\nTEXTO / ANÚNCIO FORNECIDO:\n{texto_extra}")

    if pdf_bytes:
        partes.append(types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"))

    if fotos_bytes:
        for fb, mime in fotos_bytes:
            partes.append(types.Part.from_bytes(data=fb, mime_type=mime))

    resp = client.models.generate_content(model=modelo, contents=partes)
    return _limpar_json(resp.text)
