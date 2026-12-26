"""
leitor_kml_pgv.py
Leitor universal de KML de setores censitários do IBGE (Padrão A: Censo 2022
estruturado com furos <innerBoundaryIs>; Padrão B: exportações QGIS com renda
em <description>) e consultor de PGV municipal (padrão Prefeitura do RJ).
"""
import io
import math
import re
import unicodedata
import xml.etree.ElementTree as ET
import pandas as pd


def normalizar_texto(s: str) -> str:
    s = str(s or "").upper().strip()
    return "".join(
        c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn"
    )


def _parse_ring(coord_text: str):
    pts = []
    for token in (coord_text or "").strip().split():
        parts = token.split(",")
        if len(parts) >= 2:
            try:
                pts.append((float(parts[0]), float(parts[1])))  # (lon, lat)
            except ValueError:
                continue
    return pts


def _point_in_ring(lon: float, lat: float, ring) -> bool:
    inside = False
    n = len(ring)
    if n < 3:
        return False
    j = n - 1
    for i in range(n):
        xi, yi = ring[i]
        xj, yj = ring[j]
        if ((yi > lat) != (yj > lat)) and (
            lon < (xj - xi) * (lat - yi) / (yj - yi + 1e-15) + xi
        ):
            inside = not inside
        j = i
    return inside


def _point_in_poly(lon: float, lat: float, outer, inners) -> bool:
    if not _point_in_ring(lon, lat, outer):
        return False
    for hole in inners:
        if _point_in_ring(lon, lat, hole):
            return False
    return True


def _parse_float_br(val):
    if val is None:
        return None
    s = str(val).strip()
    if not s or s.upper() in ("X", "NA", "NAN", "NONE", "-", "—"):
        return None
    # Remove currency symbols and spaces
    s = re.sub(r"[R$\s]", "", s)
    # If both dot and comma exist, dot is thousands and comma is decimal
    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def carregar_kml_ibge(file_or_path, filtro_bairros=None):
    """
    Carrega um KML do IBGE detectando automaticamente o formato:
      - Padrão A (Censo 2022): lê renda_resp_media em <SimpleData>
      - Padrão B (QGIS/Ipatinga): lê código em <name> e renda numérica em <description>
    """
    if isinstance(file_or_path, (bytes, bytearray)):
        stream = io.BytesIO(file_or_path)
    elif hasattr(file_or_path, "read"):
        file_or_path.seek(0)
        stream = file_or_path
    else:
        stream = file_or_path

    filtro_norm = (
        {normalizar_texto(b) for b in filtro_bairros} if filtro_bairros else None
    )

    setores = []
    count_padrao_a = 0

    for _, elem in ET.iterparse(stream, events=("end",)):
        if elem.tag.endswith("Placemark"):
            simple_data = {}
            name_txt = ""
            desc_txt = ""
            polys = []

            for child in elem.iter():
                tag = child.tag.split("}")[-1]
                if tag == "SimpleData":
                    simple_data[child.attrib.get("name", "")] = (child.text or "").strip()
                elif tag == "name" and not name_txt and child.text:
                    name_txt = child.text.strip()
                elif tag == "description" and not desc_txt and child.text:
                    desc_txt = child.text.strip()
                elif tag == "Polygon":
                    outer = []
                    inners = []
                    for pchild in child:
                        ptag = pchild.tag.split("}")[-1]
                        if ptag == "outerBoundaryIs":
                            for cel in pchild.iter():
                                if cel.tag.endswith("coordinates") and cel.text:
                                    outer = _parse_ring(cel.text)
                        elif ptag == "innerBoundaryIs":
                            for cel in pchild.iter():
                                if cel.tag.endswith("coordinates") and cel.text:
                                    ring = _parse_ring(cel.text)
                                    if ring:
                                        inners.append(ring)
                    if outer:
                        lons = [p[0] for p in outer]
                        lats = [p[1] for p in outer]
                        bbox = (min(lons), max(lons), min(lats), max(lats))
                        polys.append((bbox, outer, inners))

            if polys:
                bairro = simple_data.get("NM_BAIRRO", "")
                if filtro_norm and bairro and normalizar_texto(bairro) not in filtro_norm:
                    elem.clear()
                    continue

                # Detecção automática Padrão A vs Padrão B
                renda_media = None
                cd_setor = simple_data.get("CD_SETOR", "")
                if "renda_resp_media" in simple_data or "COBERTURA_IBGE" in simple_data:
                    count_padrao_a += 1
                    renda_media = _parse_float_br(simple_data.get("renda_resp_media"))
                else:
                    # Padrão B (ex.: Ipatinga QGIS com colunas deslocadas)
                    cd_setor = name_txt or cd_setor
                    # Se description for apenas número/vírgula (ex.: "3199,96")
                    renda_media = _parse_float_br(desc_txt)
                    if renda_media is None and desc_txt:
                        m = re.search(r"(\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d+|\d+\.\d+)", desc_txt)
                        if m:
                            renda_media = _parse_float_br(m.group(1))

                setores.append(
                    {
                        "cd_setor": cd_setor or name_txt,
                        "bairro": bairro,
                        "renda_media": renda_media,
                        "renda_mediana": _parse_float_br(simple_data.get("renda_resp_mediana")),
                        "esgoto": _parse_float_br(simple_data.get("pct_esgoto_rede_geral")),
                        "pavimentacao": _parse_float_br(simple_data.get("pct_via_pavimentada")),
                        "polys": polys,
                    }
                )
            elem.clear()

    formato_detectado = (
        "Padrão A (Censo 2022 Estruturado)"
        if count_padrao_a > 0
        else "Padrão B (QGIS / Renda em <description>)"
    )
    return setores, formato_detectado


def consultar_ponto_kml(lat: float, lon: float, setores: list):
    """Retorna o setor censitário contendo (lat, lon) ou o centróide mais próximo (com flag)."""
    if lat is None or lon is None or not setores:
        return None
    for s in setores:
        for bbox, outer, inners in s["polys"]:
            if bbox[0] <= lon <= bbox[1] and bbox[2] <= lat <= bbox[3]:
                if _point_in_poly(lon, lat, outer, inners):
                    res = dict(s)
                    res["match_exato"] = True
                    return res

    # Fallback: setor mais próximo (para pontos exatamente sobre o eixo da via)
    best = None
    best_dist = 1e9
    for s in setores:
        for bbox, _, _ in s["polys"]:
            clon = (bbox[0] + bbox[1]) / 2.0
            clat = (bbox[2] + bbox[3]) / 2.0
            d = math.hypot(lon - clon, lat - clat)
            if d < best_dist:
                best_dist = d
                best = s
    if best and best_dist < 0.01:  # ~1 km max tolerance
        res = dict(best)
        res["match_exato"] = False
        return res
    return None


def distancia_haversine_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371000.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return round(2 * R * math.asin(math.sqrt(a)), 1)


def carregar_pgv_rio(file_or_path) -> pd.DataFrame:
    """Lê a aba PGV_2026_R$ (ou a primeira aba com Vap/V0) da planilha da Prefeitura do RJ."""
    xls = pd.ExcelFile(file_or_path)
    aba = "PGV_2026_R$" if "PGV_2026_R$" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(xls, sheet_name=aba, skiprows=3)
    base_cols = [
        "Cod_Log", "Nome_Log", "Trecho", "Impar_Ini", "Impar_Fim",
        "Par_Ini", "Par_Fim", "Cod_Bairro", "Bairro", "Vap", "Vca", "Vlj", "Vsc", "V0"
    ]
    n_keep = min(len(base_cols), len(df.columns))
    df = df.iloc[:, :n_keep].copy()
    df.columns = base_cols[:n_keep]
    df = df.dropna(subset=["Nome_Log"])
    df["Log_Norm"] = df["Nome_Log"].apply(normalizar_texto)
    df["Bairro_Norm"] = df["Bairro"].apply(normalizar_texto)
    for col in ["Impar_Ini", "Impar_Fim", "Par_Ini", "Par_Fim", "Vap", "Vca", "Vlj", "Vsc", "V0"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def consultar_pgv(df_pgv: pd.DataFrame, endereco: str, bairro: str = "", tipologia: str = "Apto"):
    """
    Consulta valor unitário na PGV pelo nome da rua, número predial (par/ímpar) e bairro.
    Tipologia: Apto->Vap, Casa->Vca, Comercial->Vlj/Vsc, Lote->V0.
    """
    if df_pgv is None or df_pgv.empty or not endereco:
        return None

    col_map = {"Apto": "Vap", "Casa": "Vca", "Comercial": "Vlj", "Lote": "V0"}
    val_col = col_map.get(tipologia, "Vap")

    # Extrair número predial se houver
    m_num = re.search(r",\s*(\d+)", endereco) or re.search(r"\b(\d{1,5})\b", endereco)
    num = int(m_num.group(1)) if m_num else None

    # Limpar nome da rua (remove parênteses, número e prefixos comuns)
    rua_limpa = re.sub(r"\(.*?\)", "", endereco)
    rua_limpa = re.split(r",|\d+", rua_limpa)[0]
    rua_norm = normalizar_texto(rua_limpa)
    rua_norm = re.sub(r"^(RUA|R\.|AVENIDA|AV\.|AVN|ESTRADA|ESTR\.|ETR|TRAVESSA|TV\.|PRACA|PRC)\s+", "", rua_norm).strip()
    if len(rua_norm) < 3:
        return None

    sub = df_pgv[df_pgv["Log_Norm"].str.contains(re.escape(rua_norm), na=False)]
    if sub.empty:
        # Tenta últimas 2 palavras significativas
        tokens = [t for t in rua_norm.split() if len(t) > 2]
        if len(tokens) >= 2:
            sub = df_pgv[df_pgv["Log_Norm"].str.contains(re.escape(" ".join(tokens[-2:])), na=False)]
    if sub.empty:
        return None

    if bairro:
        b_norm = normalizar_texto(bairro.split("(")[0])
        sub_b = sub[sub["Bairro_Norm"].str.contains(re.escape(b_norm), na=False)]
        if not sub_b.empty:
            sub = sub_b

    if num is not None:
        is_even = (num % 2 == 0)
        ini_col, fim_col = ("Par_Ini", "Par_Fim") if is_even else ("Impar_Ini", "Impar_Fim")
        sub_n = sub[(sub[ini_col] <= num) & (sub[fim_col] >= num)]
        if not sub_n.empty:
            row = sub_n.iloc[0]
            return {
                "valor": float(row[val_col]) if pd.notna(row[val_col]) else None,
                "coluna": val_col,
                "logradouro_pgv": row["Nome_Log"],
                "trecho": row["Trecho"],
                "bairro_pgv": row["Bairro"],
            }

    row = sub.iloc[0]
    return {
        "valor": float(row[val_col]) if pd.notna(row[val_col]) else None,
        "coluna": val_col,
        "logradouro_pgv": row["Nome_Log"],
        "trecho": row["Trecho"],
        "bairro_pgv": row["Bairro"],
    }
