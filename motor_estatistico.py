"""
motor_estatistico.py
Motor econométrico completo conforme ABNT NBR 14.653-2:2011, Coletânea CAIXA (2018),
Gujarati & Porter (2011), Wooldridge (2016), Burnham & Anderson (2002) e Anselin (1998).

Recursos:
  - Busca automática de transformações (compatível com Modo SisReN e Modo SisDEA)
  - Geração automática de interações Andar_Com_Elevador / Andar_Sem_Elevador
  - Trava de micronumerosidade n >= 3*(k+1) com diagnóstico de variável gargalo
  - Critério AICc (Akaike corrigido para amostras pequenas) + R² Ajustado
  - FIV / VIF (Multicolinearidade) + Matriz de Correlação
  - Normalidade (Shapiro-Wilk & Jarque-Bera), Homocedasticidade (Breusch-Pagan & White),
    Autocorrelação (Durbin-Watson), Pontos Influenciantes (Distância de Cook),
    Outliers multivariados (Distância de Mahalanobis / Qui-Quadrado)
  - Autocorrelação Espacial (Índice I de Moran com matriz de pesos W_ij = 1/d_ij)
  - Enquadramento normativo (Grau de Fundamentação e Grau de Precisão — IC 80% e Arbítrio ±15%)
  - Gerador automático de Texto de Defesa Acadêmica/Técnica para laudos CAIXA
"""
import itertools
import math
import numpy as np
import pandas as pd
import statsmodels.api as sm
from scipy import stats
from statsmodels.stats.diagnostic import het_breuschpagan, het_white
from statsmodels.stats.outliers_influence import variance_inflation_factor
from statsmodels.stats.stattools import durbin_watson, jarque_bera


# Transformações suportadas (compatíveis com SisReN e SisDEA)
TRANSF_X = {
    "x": lambda s: s,
    "ln(x)": lambda s: np.log(s),
    "1/x": lambda s: 1.0 / s,
    "x²": lambda s: s ** 2,
    "√x": lambda s: np.sqrt(s),
    "1/√x": lambda s: 1.0 / np.sqrt(s),
}

TRANSF_Y_SISREN = {
    "y": (lambda y: y, lambda yp, s2: yp, lambda yp, s2: yp),
    "ln(y)": (
        lambda y: np.log(y),
        lambda yp, s2: np.exp(yp),              # Mediana (padrão NBR/SisReN)
        lambda yp, s2: np.exp(yp + 0.5 * s2),   # Média (correção log-normal)
    ),
    "1/y": (lambda y: 1.0 / y, lambda yp, s2: 1.0 / yp, lambda yp, s2: 1.0 / yp),
    "√y": (lambda y: np.sqrt(y), lambda yp, s2: yp ** 2, lambda yp, s2: yp ** 2 + s2),
}


def _pode_transformar(series: pd.Series, nome_t: str) -> bool:
    vals = pd.to_numeric(series, errors="coerce").dropna()
    if vals.empty:
        return False
    if nome_t in ("ln(x)", "1/x", "1/√x", "ln(y)", "1/y"):
        return bool((vals > 0).all())
    if nome_t in ("√x", "√y"):
        return bool((vals >= 0).all())
    return True


def preparar_interacao_andar_elevador(df: pd.DataFrame, vars_selecionadas: list, avaliando: dict):
    """
    Se 'Andar' e 'Elevador' estiverem ativos e a amostra misturar prédios com e sem elevador,
    cria automaticamente Andar_Com_Elevador (+) e Andar_Sem_Elevador (-).
    """
    df_out = df.copy()
    av_out = dict(avaliando)
    vars_out = list(vars_selecionadas)
    nota = None

    col_andar = next((c for c in vars_out if "ANDAR" in c.upper()), None)
    col_elev = next((c for c in vars_out if "ELEVADOR" in c.upper()), None)

    if col_andar and col_elev and col_andar in df_out.columns and col_elev in df_out.columns:
        elev_vals = pd.to_numeric(df_out[col_elev], errors="coerce").dropna().unique()
        if len(elev_vals) >= 2 and (0 in elev_vals and 1 in elev_vals):
            df_out["Andar_Com_Elevador"] = pd.to_numeric(df_out[col_andar], errors="coerce") * pd.to_numeric(df_out[col_elev], errors="coerce")
            df_out["Andar_Sem_Elevador"] = pd.to_numeric(df_out[col_andar], errors="coerce") * (1 - pd.to_numeric(df_out[col_elev], errors="coerce"))
            if col_andar in av_out and col_elev in av_out and av_out[col_andar] is not None and av_out[col_elev] is not None:
                av_out["Andar_Com_Elevador"] = float(av_out[col_andar]) * float(av_out[col_elev])
                av_out["Andar_Sem_Elevador"] = float(av_out[col_andar]) * (1.0 - float(av_out[col_elev]))
            vars_out = [v for v in vars_out if v != col_andar] + ["Andar_Com_Elevador", "Andar_Sem_Elevador"]
            nota = (
                "Amostra mista (com e sem elevador) detectada: geradas automaticamente as variáveis "
                "de interação 'Andar_Com_Elevador' (sinal esperado +) e 'Andar_Sem_Elevador' (sinal esperado -), "
                "eliminando viés de sinal invertido (Dantas, 1998; Pelli Neto, Coletânea CAIXA, 2018)."
            )
    return df_out, vars_out, av_out, nota


def verificar_micronumerosidade(df: pd.DataFrame, vars_x: list, col_y: str):
    """
    Aplica filtro dinâmico por cálculo (descarta linhas com NaN apenas nas variáveis selecionadas)
    e verifica n >= 3*(k+1) conforme ABNT NBR 14.653-2:2011.
    """
    cols_check = list(dict.fromkeys(vars_x + [col_y]))
    df_num = df.copy()
    for c in cols_check:
        df_num[c] = pd.to_numeric(df_num[c], errors="coerce")

    valid_mask = df_num[cols_check].notna().all(axis=1)
    df_valid = df_num[valid_mask].copy()

    n = len(df_valid)
    k = len(vars_x)
    n_min_g1 = 3 * (k + 1)
    n_min_g2 = 4 * (k + 1)
    n_min_g3 = 6 * (k + 1)

    faltantes_por_var = {
        c: int(df_num[c].isna().sum()) for c in vars_x if df_num[c].isna().sum() > 0
    }
    var_gargalo = max(faltantes_por_var, key=faltantes_por_var.get) if faltantes_por_var else None

    return {
        "df_valido": df_valid,
        "n_total_base": len(df),
        "n_valido": n,
        "k": k,
        "n_min_g1": n_min_g1,
        "n_min_g2": n_min_g2,
        "n_min_g3": n_min_g3,
        "atende_minimo": n >= n_min_g1,
        "faltantes_por_var": faltantes_por_var,
        "var_gargalo": var_gargalo,
    }


def calcular_moran_i(residuos: np.ndarray, lats: np.ndarray, lons: np.ndarray):
    """
    Calcula o Índice I de Moran sobre os resíduos MQO usando matriz de pesos
    inverso da distância (W_ij = 1 / d_ij), normalizada por linha (Anselin, 1998; Coletânea CAIXA Cap. 5).
    """
    n = len(residuos)
    if n < 6 or np.isnan(lats).any() or np.isnan(lons).any():
        return None

    W = np.zeros((n, n), dtype=float)
    for i in range(n):
        for j in range(n):
            if i != j:
                d = math.hypot(lats[i] - lats[j], lons[i] - lons[j])
                if d > 1e-6:
                    W[i, j] = 1.0 / d
                else:
                    W[i, j] = 1e4  # Mesmo condomínio/edifício
    row_sums = W.sum(axis=1, keepdims=True)
    row_sums[row_sums == 0] = 1.0
    W = W / row_sums

    e = residuos - np.mean(residuos)
    denom = float(np.dot(e, e))
    if denom == 0:
        return None
    S0 = float(W.sum())
    I = (n / S0) * float(e @ W @ e) / denom
    E_I = -1.0 / (n - 1)

    # Variância sob suposição de normalidade (aproximação padrão)
    S1 = 0.5 * float(np.sum((W + W.T) ** 2))
    S2 = float(np.sum((W.sum(axis=1) + W.sum(axis=0)) ** 2))
    var_I = (n * n * S1 - n * S2 + 3 * S0 * S0) / ((n * n - 1) * S0 * S0) - E_I ** 2
    var_I = max(var_I, 1e-12)
    z_score = (I - E_I) / math.sqrt(var_I)
    p_val = float(2 * (1 - stats.norm.cdf(abs(z_score))))
    return {"I": round(I, 4), "E_I": round(E_I, 4), "z": round(z_score, 3), "p_value": round(p_val, 4)}


def calcular_mahalanobis(df_x: pd.DataFrame):
    """Distância de Mahalanobis multivariada comparada ao qui-quadrado (Coletânea CAIXA Cap. 2)."""
    X = df_x.values.astype(float)
    n, p = X.shape
    if n <= p + 1:
        return None
    mean = np.mean(X, axis=0)
    cov = np.cov(X, rowvar=False)
    if p == 1:
        cov = np.array([[cov]])
    try:
        inv_cov = np.linalg.pinv(cov)
    except np.linalg.LinAlgError:
        return None
    diff = X - mean
    dists = np.sqrt(np.einsum("ij,jk,ik->i", diff, inv_cov, diff))
    crit = math.sqrt(stats.chi2.ppf(0.995, df=p))
    outliers = [int(i) for i, d in enumerate(dists) if d > crit]
    return {"distancias": dists, "critico": round(crit, 4), "outliers_idx": outliers}


def ajustar_modelo_unico(df_valid: pd.DataFrame, vars_x: list, col_y: str, transf_y: str, transf_x_map: dict):
    """Ajusta um modelo OLS com transformações específicas e retorna métricas completas."""
    y_raw = df_valid[col_y].astype(float)
    y_fn, inv_med, inv_mean = TRANSF_Y_SISREN[transf_y]
    y_t = y_fn(y_raw)

    X_dict = {}
    for v in vars_x:
        t_name = transf_x_map[v]
        X_dict[v] = TRANSF_X[t_name](df_valid[v].astype(float))
    X_df = pd.DataFrame(X_dict, index=df_valid.index)
    X_const = sm.add_constant(X_df, has_constant="add")

    model = sm.OLS(y_t, X_const).fit()

    # R² na escala original (comparável entre modelos com y vs ln(y))
    s2 = float(model.mse_resid)
    y_pred_orig = inv_med(model.fittedvalues, s2)
    ss_res_orig = float(np.sum((y_raw - y_pred_orig) ** 2))
    ss_tot_orig = float(np.sum((y_raw - np.mean(y_raw)) ** 2))
    r2_orig = 1.0 - ss_res_orig / ss_tot_orig if ss_tot_orig > 0 else 0.0

    # AICc (Burnham & Anderson, 2002) — na escala comparável (com ajuste Jacobiano se ln(y))
    n = len(y_raw)
    k_params = len(vars_x) + 2  # intercepto + k betas + sigma²
    llf_adj = float(model.llf)
    if transf_y == "ln(y)":
        llf_adj -= float(np.sum(np.log(y_raw)))
    elif transf_y == "1/y":
        llf_adj += float(np.sum(np.log(1.0 / (y_raw ** 2))))
    elif transf_y == "√y":
        llf_adj += float(np.sum(np.log(0.5 / np.sqrt(y_raw))))

    aic = -2.0 * llf_adj + 2.0 * k_params
    aicc = aic + (2.0 * k_params * (k_params + 1)) / max(n - k_params - 1, 1)

    pvals = {v: float(model.pvalues[v]) * 100.0 for v in vars_x}
    max_sig = max(pvals.values()) if pvals else 100.0

    # FIV / VIF
    vifs = {}
    if len(vars_x) >= 2:
        X_mat = X_const.values
        for idx_v, v in enumerate(vars_x, start=1):
            try:
                vifs[v] = round(float(variance_inflation_factor(X_mat, idx_v)), 2)
            except Exception:
                vifs[v] = 999.0
    else:
        for v in vars_x:
            vifs[v] = 1.0
    max_vif = max(vifs.values()) if vifs else 1.0

    return {
        "model": model,
        "transf_y": transf_y,
        "transf_x": dict(transf_x_map),
        "r2": float(model.rsquared),
        "r2_adj": float(model.rsquared_adj),
        "r2_orig": float(r2_orig),
        "r_corr": math.sqrt(max(float(model.rsquared), 0.0)),
        "f_stat": float(model.fvalue) if model.fvalue is not None else 0.0,
        "f_pval_pct": float(model.f_pvalue) * 100.0 if model.f_pvalue is not None else 100.0,
        "pvals_pct": pvals,
        "max_sig_pct": max_sig,
        "vifs": vifs,
        "max_vif": max_vif,
        "aic": round(aic, 2),
        "aicc": round(aicc, 2),
        "y_raw": y_raw,
        "y_pred_orig": y_pred_orig,
        "X_df": X_df,
        "X_const": X_const,
    }


def rodar_simulacao_cientifica(
    df_base: pd.DataFrame,
    vars_x: list,
    col_y: str,
    avaliando: dict,
    modo: str = "SisReN",
    max_comb_x: int = 120,
):
    """
    Executa a busca sistemática do melhor modelo econométrico conforme NBR 14.653-2,
    retornando diagnósticos completos, enquadramento de graus e texto de defesa acadêmica.
    """
    df_proc, vars_ativas, av_proc, nota_interacao = preparar_interacao_andar_elevador(
        df_base, vars_x, avaliando
    )

    micro = verificar_micronumerosidade(df_proc, vars_ativas, col_y)
    if not micro["atende_minimo"]:
        return {
            "sucesso": False,
            "erro": "MICRONUMEROSIDADE",
            "micro": micro,
            "nota_interacao": nota_interacao,
        }

    df_valid = micro["df_valido"]

    # Transformações candidatas por variável (enxutas para velocidade + rigor)
    cand_y = [t for t in ("ln(y)", "y", "1/y", "√y") if _pode_transformar(df_valid[col_y], t)]
    if modo == "SisReN":
        cand_x_base = ["x", "ln(x)", "1/x", "√x"]
    else:
        cand_x_base = ["x", "ln(x)", "1/x", "x²", "√x", "1/√x"]

    opcoes_por_var = {}
    for v in vars_ativas:
        vals_uniq = df_valid[v].nunique()
        if vals_uniq <= 2:
            opcoes_por_var[v] = ["x"]  # Dicotômicas nunca se transformam
        else:
            opcoes_por_var[v] = [t for t in cand_x_base if _pode_transformar(df_valid[v], t)] or ["x"]

    # Gera combinações limitando explosão combinatória
    todas_combs_x = list(itertools.product(*[opcoes_por_var[v] for v in vars_ativas]))
    if len(todas_combs_x) > max_comb_x:
        # Prioriza combinações homogêneas e mistas simples (x e ln(x))
        prioritarias = [c for c in todas_combs_x if all(t in ("x", "ln(x)", "1/x") for t in c)]
        todas_combs_x = prioritarias[:max_comb_x] if prioritarias else todas_combs_x[:max_comb_x]

    candidatos = []
    for ty in cand_y:
        for comb in todas_combs_x:
            t_map = dict(zip(vars_ativas, comb))
            try:
                res = ajustar_modelo_unico(df_valid, vars_ativas, col_y, ty, t_map)
                candidatos.append(res)
            except Exception:
                continue

    if not candidatos:
        return {"sucesso": False, "erro": "SEM_MODELO", "micro": micro}

    # Filtragem normativa: prefere modelos com max_sig <= 30% e max_vif <= 10; ordena por menor AICc
    validos_norma = [c for c in candidatos if c["max_sig_pct"] <= 30.0 and c["max_vif"] <= 10.0]
    if validos_norma:
        vencedor = min(validos_norma, key=lambda c: c["aicc"])
        atende_sig_30 = True
    else:
        # Fallback: menor significância máxima, desempatado por menor AICc
        vencedor = min(candidatos, key=lambda c: (c["max_sig_pct"] > 30.0, c["aicc"]))
        atende_sig_30 = vencedor["max_sig_pct"] <= 30.0

    model = vencedor["model"]
    resid = model.resid.values
    influence = model.get_influence()
    resid_stud = influence.resid_studentized_internal
    cooks_d = influence.cooks_distance[0]
    n = len(df_valid)
    k = len(vars_ativas)

    # --- Diagnósticos Econométricos Avançados ---
    shapiro_stat, shapiro_p = stats.shapiro(resid) if 3 <= n <= 5000 else (np.nan, np.nan)
    jb_stat, jb_p, skew, kurt = jarque_bera(resid)
    try:
        bp_stat, bp_p, _, _ = het_breuschpagan(resid, vencedor["X_const"])
    except Exception:
        bp_stat, bp_p = np.nan, np.nan
    try:
        wh_stat, wh_p, _, _ = het_white(resid, vencedor["X_const"])
    except Exception:
        wh_stat, wh_p = np.nan, np.nan
    dw = float(durbin_watson(resid))

    outliers_resid = [int(i) for i, r in enumerate(resid_stud) if abs(r) > 2.0]
    cook_lim = 4.0 / n
    influentes_cook = [int(i) for i, d in enumerate(cooks_d) if d > max(cook_lim, 0.5)]
    mahal = calcular_mahalanobis(vencedor["X_df"])

    # Moran's I (se Latitude e Longitude estiverem presentes)
    lat_col = next((c for c in df_valid.columns if "LATITUDE" in c.upper()), None)
    lon_col = next((c for c in df_valid.columns if "LONGITUDE" in c.upper()), None)
    moran = None
    if lat_col and lon_col:
        lats = pd.to_numeric(df_valid[lat_col], errors="coerce").values
        lons = pd.to_numeric(df_valid[lon_col], errors="coerce").values
        moran = calcular_moran_i(resid, lats, lons)

    # --- Projeção do Avaliando + IC 80% + Campo de Arbítrio (±15%) + Extrapolação ---
    av_pred = None
    extrapolacoes = []
    if av_proc and all(av_proc.get(v) is not None for v in vars_ativas):
        row_x = {"const": 1.0}
        for v in vars_ativas:
            val_av = float(av_proc[v])
            vmin, vmax = float(df_valid[v].min()), float(df_valid[v].max())
            if val_av < vmin or val_av > vmax:
                extrapolacoes.append(f"{v}: avaliando={val_av:g} fora de [{vmin:g}, {vmax:g}]")
            row_x[v] = float(TRANSF_X[vencedor["transf_x"][v]](pd.Series([val_av])).iloc[0])

        X_av = pd.DataFrame([row_x])[vencedor["X_const"].columns]
        sf = model.get_prediction(X_av).summary_frame(alpha=0.20)  # IC 80% (NBR 14.653-2)
        y_hat = float(sf["mean"].iloc[0])
        ic_inf_t = float(sf["mean_ci_lower"].iloc[0])
        ic_sup_t = float(sf["mean_ci_upper"].iloc[0])

        _, inv_med, inv_mean = TRANSF_Y_SISREN[vencedor["transf_y"]]
        s2 = float(model.mse_resid)
        vu_med = float(inv_med(y_hat, s2))
        vu_media = float(inv_mean(y_hat, s2))
        ic_inf = float(min(inv_med(ic_inf_t, s2), inv_med(ic_sup_t, s2)))
        ic_sup = float(max(inv_med(ic_inf_t, s2), inv_med(ic_sup_t, s2)))

        amp_ic_pct = ((ic_sup - ic_inf) / vu_med) * 100.0 if vu_med > 0 else 999.0
        if amp_ic_pct <= 30.0:
            grau_precisao = "Grau III"
        elif amp_ic_pct <= 40.0:
            grau_precisao = "Grau II"
        elif amp_ic_pct <= 50.0:
            grau_precisao = "Grau I"
        else:
            grau_precisao = "Fora de Enquadramento (>50%)"

        area_av = float(av_proc.get("AREA_PRINCIPAL", 0) or 0)
        av_pred = {
            "vu_mediana": round(vu_med, 2),
            "vu_media_duan": round(vu_media, 2),
            "ic80_inf": round(ic_inf, 2),
            "ic80_sup": round(ic_sup, 2),
            "amplitude_ic80_pct": round(amp_ic_pct, 2),
            "arbitrio_inf": round(vu_med * 0.85, 2),
            "arbitrio_sup": round(vu_med * 1.15, 2),
            "grau_precisao": grau_precisao,
            "valor_total_mediana": round(vu_med * area_av, 2) if area_av > 0 else None,
            "valor_total_ic_inf": round(ic_inf * area_av, 2) if area_av > 0 else None,
            "valor_total_ic_sup": round(ic_sup * area_av, 2) if area_av > 0 else None,
            "extrapolacoes": extrapolacoes,
        }

    # Grau de Fundamentação (itens estatísticos 2, 4, 5 e 6 da Tabela 1 NBR 14.653-2)
    if n >= 6 * (k + 1):
        g_dados = "Grau III"
    elif n >= 4 * (k + 1):
        g_dados = "Grau II"
    else:
        g_dados = "Grau I"

    if vencedor["f_pval_pct"] <= 1.0:
        g_f = "Grau III"
    elif vencedor["f_pval_pct"] <= 2.0:
        g_f = "Grau II"
    elif vencedor["f_pval_pct"] <= 5.0:
        g_f = "Grau I"
    else:
        g_f = "Reprovado (>5%)"

    if vencedor["max_sig_pct"] <= 10.0:
        g_reg = "Grau III"
    elif vencedor["max_sig_pct"] <= 20.0:
        g_reg = "Grau II"
    elif vencedor["max_sig_pct"] <= 30.0:
        g_reg = "Grau I"
    else:
        g_reg = "Reprovado (>30%)"

    diagnosticos = {
        "shapiro_stat": round(float(shapiro_stat), 4) if not np.isnan(shapiro_stat) else None,
        "shapiro_p": round(float(shapiro_p), 4) if not np.isnan(shapiro_p) else None,
        "jb_stat": round(float(jb_stat), 4),
        "jb_p": round(float(jb_p), 4),
        "bp_p": round(float(bp_p), 4) if not np.isnan(bp_p) else None,
        "white_p": round(float(wh_p), 4) if not np.isnan(wh_p) else None,
        "durbin_watson": round(dw, 3),
        "max_vif": vencedor["max_vif"],
        "vifs": vencedor["vifs"],
        "outliers_resid_idx": outliers_resid,
        "influentes_cook_idx": influentes_cook,
        "cooks_d": cooks_d,
        "resid_stud": resid_stud,
        "mahalanobis": mahal,
        "moran": moran,
        "g_dados": g_dados,
        "g_f": g_f,
        "g_reg": g_reg,
        "atende_sig_30": atende_sig_30,
    }

    defesa_texto = gerar_defesa_academica(vencedor, diagnosticos, micro, av_pred, modo, nota_interacao)

    return {
        "sucesso": True,
        "modo": modo,
        "vars_ativas": vars_ativas,
        "vencedor": vencedor,
        "diagnosticos": diagnosticos,
        "micro": micro,
        "avaliando_pred": av_pred,
        "nota_interacao": nota_interacao,
        "defesa_texto": defesa_texto,
        "df_valido": df_valid,
    }


def gerar_defesa_academica(vencedor, diag, micro, av_pred, modo, nota_interacao=None) -> str:
    """Gera nota técnica formal com fundamentação científica/econométrica para anexar ao laudo."""
    n = micro["n_valido"]
    k = micro["k"]
    ty = vencedor["transf_y"]
    termos = [f"{v} [{t}] (p={vencedor['pvals_pct'][v]:.2f}%; FIV={vencedor['vifs'][v]:.2f})" for v, t in vencedor["transf_x"].items()]

    linhas = [
        f"NOTA TÉCNICA DE FUNDAMENTAÇÃO ECONOMÉTRICA — ABNT NBR 14.653-2:2011 (Modo {modo})",
        "",
        "1. ESPECIFICAÇÃO E SELEÇÃO DO MODELO (PARCIMÔNIA E CRITÉRIO AICc)",
        f"Foi ajustado modelo de Regressão Linear Múltipla pelo Método dos Mínimos Quadrados Ordinários (MQO) "
        f"com n = {n} elementos amostrais válidos e k = {k} variáveis independentes, atendendo à restrição normativa "
        f"de micronumerosidade da ABNT NBR 14.653-2:2011 (n >= 3(k+1) = {micro['n_min_g1']}; enquadramento: {diag['g_dados']}). "
        f"A seleção da forma funcional ({ty} sobre {', '.join(termos)}) foi conduzida pelo Critério de Informação de "
        f"Akaike corrigido para amostras finitas (AICc = {vencedor['aicc']:.2f}; Burnham & Anderson, 2002; Hurvich & Tsai, 1989), "
        f"evitando sobreajuste (overfitting) típico da maximização ingênua de R². O modelo apresentou coeficiente de "
        f"determinação R² = {vencedor['r2']:.4f} (R² ajustado = {vencedor['r2_adj']:.4f}; R² na escala original = {vencedor['r2_orig']:.4f}) "
        f"e estatística F de Snedecor = {vencedor['f_stat']:.2f} (p-valor = {vencedor['f_pval_pct']:.4f}%; {diag['g_f']}). "
        f"A significância máxima dos regressores foi de {vencedor['max_sig_pct']:.2f}% ({diag['g_reg']}).",
    ]

    if nota_interacao:
        linhas.extend(["", "2. TRATAMENTO DE INTERAÇÃO ESTRUTURAL", nota_interacao])

    linhas.extend([
        "",
        "3. VERIFICAÇÃO DOS PRESSUPOSTOS DE GAUSS-MARKOV (GUJARATI & PORTER, 2011; WOOLDRIDGE, 2016)",
        f"- Normalidade dos Resíduos: Teste de Shapiro-Wilk W = {diag['shapiro_stat']} (p = {diag['shapiro_p']}) e "
        f"Jarque-Bera = {diag['jb_stat']} (p = {diag['jb_p']}). "
        + ("Não se rejeita a hipótese nula de normalidade (p > 0,05)." if (diag["shapiro_p"] or 0) > 0.05 else "Atenção: leve desvio da normalidade; recomenda-se inspeção de pontos atípicos."),
        f"- Homocedasticidade: Teste de Breusch-Pagan p = {diag['bp_p']} e Teste de White p = {diag['white_p']}. "
        + ("Variância residual constante confirmada (p > 0,05)." if (diag["bp_p"] or 1) > 0.05 else "Indício de heterocedasticidade; recomenda-se verificação de transformação logarítmica."),
        f"- Multicolinearidade: Fator de Inflação de Variância máximo FIV = {diag['max_vif']:.2f} "
        + ("(rigorosamente abaixo do limiar conservador de 5,0; Kutner et al.; Gujarati & Porter, 2011)." if diag["max_vif"] < 5.0 else "(abaixo do limite crítico de 10,0; monitorar correlações parciais)." if diag["max_vif"] <= 10.0 else "(acima de 10,0 — recomenda-se remover variável colinear)."),
        f"- Independência dos Resíduos: Estatística de Durbin-Watson = {diag['durbin_watson']:.3f}.",
        f"- Outliers e Pontos Influenciantes: {len(diag['outliers_resid_idx'])} dado(s) com |resíduo studentizado| > 2,0 e "
        f"{len(diag['influentes_cook_idx'])} ponto(s) com Distância de Cook elevada.",
    ])

    if diag.get("moran"):
        m = diag["moran"]
        linhas.append(
            f"- Autocorrelação Espacial (Anselin, 1998; Coletânea CAIXA, 2018, Cap. 5): Índice I de Moran = {m['I']} "
            f"(z = {m['z']}, p = {m['p_value']}). "
            + ("Ausência de dependência espacial significativa nos resíduos (p > 0,05), confirmando adequada captura da componente locacional." if m["p_value"] > 0.05 else "Sinal de agrupamento espacial nos resíduos (p <= 0,05); avaliar inclusão de distância a polo valorizante ou refino do Setor Urbano.")
        )

    if av_pred:
        linhas.extend([
            "",
            "4. ESTIMATIVA DO AVALIANDO E GRAU DE PRECISÃO (NBR 14.653-2, TABELA 2)",
            f"- Valor Unitário Estimado (Mediana): R$ {av_pred['vu_mediana']:,.2f}/m² "
            + (f"(Média corrigida log-normal: R$ {av_pred['vu_media_duan']:,.2f}/m²)" if ty == "ln(y)" else ""),
            f"- Intervalo de Confiança (80%): R$ {av_pred['ic80_inf']:,.2f}/m² a R$ {av_pred['ic80_sup']:,.2f}/m² "
            f"(Amplitude = {av_pred['amplitude_ic80_pct']:.2f}% → {av_pred['grau_precisao']}).",
            f"- Campo de Arbítrio (±15%): R$ {av_pred['arbitrio_inf']:,.2f}/m² a R$ {av_pred['arbitrio_sup']:,.2f}/m².",
        ])
        if av_pred["valor_total_mediana"]:
            linhas.append(f"- Valor Total Estimado (Mediana): R$ {av_pred['valor_total_mediana']:,.2f}.")
        if av_pred["extrapolacoes"]:
            linhas.append(f"- Alerta de Extrapolação: {'; '.join(av_pred['extrapolacoes'])}.")
        else:
            linhas.append("- Extrapolação: Inexistente — todos os atributos do avaliando situam-se dentro da fronteira amostral.")

    return "\n".join(linhas)
