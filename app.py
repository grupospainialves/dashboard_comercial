import gc
import io
import os
import re
import time
import unicodedata
import urllib.request
from datetime import date, datetime
from functools import wraps
from zoneinfo import ZoneInfo
from flask import Flask, render_template, request, redirect, url_for, session, jsonify
import pandas as pd

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "spaini-alves-dash-chave-secreta")

# Link de exportação XLSX da planilha Usuarios_App.xlsx no Google Drive
DEFAULT_USERS_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1Xl9X1r42BC6dy403732MqDqE-bHxufhl/export?format=xlsx"
)
USERS_SHEET_URL = os.environ.get("USERS_SHEET_URL", DEFAULT_USERS_URL)

# De-Para das lojas
DE_PARA_LOJAS = [
    {
        "id_pv": "134",
        "ponto_venda": "134:Rua 14 De Julho",
        "cnpj": "41619151000100",
        "loja": "14 Julho",
        "endereco": "Rua 14 de Julho, Campo Grande, MS",
        "companhia": "HS RUA 14 DE JULHO CENTRO",
    },
    {
        "id_pv": "135",
        "ponto_venda": "135:Shopping Campo Grande",
        "cnpj": "21146780000152",
        "loja": "Shop CG",
        "endereco": "Shopping Campo Grande, Campo Grande, MS",
        "companhia": "HS SHOPPING CAMPO GRANDE",
    },
    {
        "id_pv": "434",
        "ponto_venda": "434:Shopping Avenida Center - Dourados",
        "cnpj": "12818481000126",
        "loja": "Avenida",
        "endereco": "Shopping Avenida, Dourados, MS",
        "companhia": "HS SHOPPING AVENIDA CENTE",
    },
    {
        "id_pv": "471",
        "ponto_venda": "471:Norte Sul Plaza",
        "cnpj": "26509212000192",
        "loja": "NS",
        "endereco": "Shopping Norte Sul, Campo Grande, MS",
        "companhia": "HS NORTE SUL PLAZA",
    },
    {
        "id_pv": "675",
        "ponto_venda": "675:Av Doutor Weimar Gonçalves Torres",
        "cnpj": "26409936000164",
        "loja": "Weimar",
        "endereco": "Av. Weimar, Dourados, MS",
        "companhia": "HS AVENIDA DOUTOR WEIMAR",
    },
]

LOJAS_ORDEM = ["14 Julho", "Shop CG", "Avenida", "NS", "Weimar"]

CNPJ_TO_LOJA = {item["cnpj"]: item["loja"] for item in DE_PARA_LOJAS}
PV_COD_TO_LOJA = {item["id_pv"]: item["loja"] for item in DE_PARA_LOJAS}
PV_TEXT_TO_LOJA = {item["ponto_venda"].strip().lower(): item["loja"] for item in DE_PARA_LOJAS}
COMPANHIA_TO_LOJA = {item["companhia"].strip().lower(): item["loja"] for item in DE_PARA_LOJAS}

MES_NOME_TO_NUM = {
    "jan": 1, "janeiro": 1,
    "fev": 2, "fevereiro": 2,
    "mar": 3, "marco": 3, "março": 3,
    "abr": 4, "abril": 4,
    "mai": 5, "maio": 5,
    "jun": 6, "junho": 6,
    "jul": 7, "julho": 7,
    "ago": 8, "agosto": 8,
    "set": 9, "setembro": 9,
    "out": 10, "outubro": 10,
    "nov": 11, "novembro": 11,
    "dez": 12, "dezembro": 12,
}

_USERS_CACHE = {"data": {}, "expires_at": 0.0}


def get_ref_date() -> date:
    """Retorna a data atual automatizada no fuso de Campo Grande/MS."""
    try:
        return datetime.now(ZoneInfo("America/Campo_Grande")).date()
    except Exception:
        return date.today()


def get_ref_chave_crono(ref_date: date | None = None) -> int:
    """
    Chave cronológica com quinzena (usada no Indicador 2):
- Antes do dia 15 -> quinzena 1
- A partir do dia 15 -> quinzena 2
    """
    d = ref_date or get_ref_date()
    quinzena = 1 if d.day < 15 else 2
    return (d.year % 100) * 10000 + d.month * 100 + quinzena


def get_ref_chave_mes(ref_date: date | None = None) -> int:
    """
    Chave cronológica mensal no formato YYMM (sem considerar quinzena):
    Tudo que for estritamente menor que YYMM atual (mês passado para trás) é atrasado.
    """
    d = ref_date or get_ref_date()
    return (d.year % 100) * 100 + d.month


def _norm_str(val) -> str:
    if val is None or pd.isna(val):
        return ""
    txt = unicodedata.normalize("NFKD", str(val))
    txt = "".join(ch for ch in txt if not unicodedata.combining(ch))
    txt = txt.replace("–", "-").replace("—", "-")
    return " ".join(txt.strip().lower().split())


def find_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    norm_map = {_norm_str(c): c for c in df.columns}
    for cand in candidates:
        key = _norm_str(cand)
        if key in norm_map:
            return norm_map[key]
    return None


def norm_digits(val) -> str:
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if re.match(r"^\d+\.0$", s):
        s = s[:-2]
    return re.sub(r"\D+", "", s)


def map_loja_from_cnpj_or_pv(cnpj_val=None, pv_val=None) -> str | None:
    c = norm_digits(cnpj_val)
    if c and c in CNPJ_TO_LOJA:
        return CNPJ_TO_LOJA[c]

    if pv_val is not None and not pd.isna(pv_val):
        s = str(pv_val).strip()
        prefix = s.split(":")[0].strip()
        cod = norm_digits(prefix)
        if cod in PV_COD_TO_LOJA:
            return PV_COD_TO_LOJA[cod]
        low = s.lower()
        if low in PV_TEXT_TO_LOJA:
            return PV_TEXT_TO_LOJA[low]
        if low in COMPANHIA_TO_LOJA:
            return COMPANHIA_TO_LOJA[low]
    return None


def resolver_loja_usuario(username: str | None) -> str | None:
    """
    Retorna:
- None se o usuário tiver acesso irrestrito ('SpainiAlves')
- O nome oficial da loja em LOJAS_ORDEM se for um usuário de loja
    """
    if not username:
        return None

    u_norm = _norm_str(username)
    if u_norm == _norm_str("SpainiAlves"):
        return None

    for loja in LOJAS_ORDEM:
        if _norm_str(loja) == u_norm:
            return loja

    for item in DE_PARA_LOJAS:
        if norm_digits(username) and norm_digits(username) == item["cnpj"]:
            return item["loja"]
        if _norm_str(username) in {
            _norm_str(item["loja"]),
            _norm_str(item["id_pv"]),
            _norm_str(item["ponto_venda"]),
            _norm_str(item["companhia"]),
        }:
            return item["loja"]

    return None


def parse_embarque(val):
    """
    Extrai mês (mm), ano (yy) e quinzena (q, opcional para mês/ano).
    Retorna (chave_crono_int, chave_mes_int, mmyy_str, mmyyq_str).
    """
    if pd.isna(val):
        return None, None, None, None
    s = str(val).strip()

    m_q = re.match(r"^(\d{2})(\d{2})-([12])$", s)
    if m_q:
        mm, yy, q = int(m_q.group(1)), int(m_q.group(2)), int(m_q.group(3))
        if not (1 <= mm <= 12):
            return None, None, None, None
        chave_crono = yy * 10000 + mm * 100 + q
        chave_mes = yy * 100 + mm
        mmyy = f"{mm:02d}{yy:02d}"
        mmyyq = f"{mm:02d}{yy:02d}-{q}"
        return chave_crono, chave_mes, mmyy, mmyyq

    m_mmyy = re.match(r"^(\d{2})(\d{2})$", s)
    if m_mmyy:
        mm, yy = int(m_mmyy.group(1)), int(m_mmyy.group(2))
        if not (1 <= mm <= 12):
            return None, None, None, None
        chave_mes = yy * 100 + mm
        mmyy = f"{mm:02d}{yy:02d}"
        return None, chave_mes, mmyy, None

    return None, None, None, None


def _clean_int_or_str(val) -> str:
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def _parse_ano_int(val) -> int | None:
    s = _clean_int_or_str(val)
    if not s:
        return None
    if re.match(r"^\d{4}$", s):
        return int(s)
    if re.match(r"^\d{2}$", s):
        yy = int(s)
        return 2000 + yy if yy < 70 else 1900 + yy
    return None


def _parse_mes_num(val) -> int | None:
    if val is None or pd.isna(val):
        return None
    s = _clean_int_or_str(val)
    if not s:
        return None
    if s.isdigit():
        m = int(s)
        return m if 1 <= m <= 12 else None
    key = _norm_str(s).rstrip(".")
    if key in MES_NOME_TO_NUM:
        return MES_NOME_TO_NUM[key]
    key3 = key[:3]
    return MES_NOME_TO_NUM.get(key3)


def _format_periodo_label(anos_set: set[int], meses_nums: list[int], mes_labels_map: dict[int, str]) -> str:
    anos_ord = sorted(anos_set)
    ano_txt = ", ".join(str(a) for a in anos_ord) if anos_ord else "Todos"
    if not meses_nums:
        return f"Todos/{ano_txt}"
    mes_txt = ", ".join(mes_labels_map.get(m, f"{m:02d}") for m in sorted(set(meses_nums)))
    return f"{mes_txt}/{ano_txt}"


def get_valid_users(force_reload: bool = False) -> dict[str, str]:
    now = time.time()
    if not force_reload and _USERS_CACHE["data"] and now < _USERS_CACHE["expires_at"]:
        return _USERS_CACHE["data"]

    try:
        req = urllib.request.Request(
            USERS_SHEET_URL,
            headers={"User-Agent": "Mozilla/5.0"}
        )
        with urllib.request.urlopen(req, timeout=15) as resp:
            raw_bytes = resp.read()

        df_u = pd.read_excel(io.BytesIO(raw_bytes), engine="openpyxl")
        col_user = find_col(df_u, ["Usuário", "Usuario"])
        col_pass = find_col(df_u, ["Senha"])

        if not col_user or not col_pass:
            raise ValueError("Colunas 'Usuário' e 'Senha' não encontradas na planilha.")

        users_dict = {}
        for _, row in df_u[[col_user, col_pass]].dropna().iterrows():
            u = str(row[col_user]).strip()
            p = _clean_int_or_str(row[col_pass])
            if u and p:
                users_dict[u] = p

        del df_u, raw_bytes
        gc.collect()

        if users_dict:
            _USERS_CACHE["data"] = users_dict
            _USERS_CACHE["expires_at"] = now + 300
        return _USERS_CACHE["data"]
    except Exception as e:
        print(f"[ERRO] Falha ao carregar Usuarios_App.xlsx: {e}")
        return _USERS_CACHE["data"]


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def load_excel_safe(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        print(f"[AVISO] Arquivo não encontrado: {path}")
        return pd.DataFrame()
    df = pd.read_excel(path, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def build_datasets():
    ref_date = get_ref_date()
    ref_chave_crono = get_ref_chave_crono(ref_date)

    base_dir = os.path.join(os.path.dirname(__file__), "data")
    path_consolidado = os.path.join(base_dir, "Relatorio_Consolidado_Geral.xlsx")
    path_sem_vendas = os.path.join(base_dir, "Relatorio_Final_Sem_Vendas.xlsx")
    path_vendas = os.path.join(base_dir, "Tab_vendas.xlsx")
    path_estoque = os.path.join(base_dir, "Estoque.xlsx")
    path_colecao_atual = os.path.join(base_dir, "Colecao_atual.xlsx")

    # --- Coleção Atual (Indicador 8) ---
    df_col_atual = load_excel_safe(path_colecao_atual)
    colecoes_atuais_norm = set()
    colecao_atual_label = ""
    if not df_col_atual.empty:
        col_atual_col = find_col(df_col_atual, ["Coleção", "Colecao"])
        if col_atual_col:
            labels_encontrados = []
            for v in df_col_atual[col_atual_col].dropna().tolist():
                txt = str(v).strip()
                norm_v = _norm_str(txt)
                if norm_v:
                    colecoes_atuais_norm.add(norm_v)
                    if txt not in labels_encontrados:
                        labels_encontrados.append(txt)
            colecao_atual_label = ", ".join(labels_encontrados)
    del df_col_atual
    gc.collect()

    # --- 1. Relatorio_Consolidado_Geral.xlsx (Indicadores 1, 2, 6, Pendente Ind 5 e Cancelamentos Ind 8) ---
    df_c = load_excel_safe(path_consolidado)

    if not df_c.empty:
        cnpj_col = find_col(df_c, ["Cnpj", "CNPJ"])
        pv_col = find_col(df_c, ["Ponto Venda Cód", "Ponto Venda Cod"])
        pecas_col = find_col(df_c, ["Peças", "Pecas"])
        artigo_col = find_col(df_c, ["Artigo"])
        item_col = find_col(df_c, ["Item"])
        embarque_col = find_col(df_c, ["Embarque"])
        status_col = find_col(df_c, ["Status"])
        colecao_col_c = find_col(df_c, ["Coleção", "Colecao"])
        motivo_col_c = find_col(df_c, ["Motivo"])

        df_c["Loja"] = [
            map_loja_from_cnpj_or_pv(
                df_c[cnpj_col].iloc[i] if cnpj_col else None,
                df_c[pv_col].iloc[i] if pv_col else None,
            )
            for i in range(len(df_c))
        ]
        df_c = df_c[df_c["Loja"].notna()].copy()

        df_c["Pecas_num"] = (
            pd.to_numeric(df_c[pecas_col], errors="coerce").fillna(0.0)
            if pecas_col else 0.0
        )
        df_c["Status_clean"] = (
            df_c[status_col].astype(str).str.strip().str.capitalize()
            if status_col else ""
        )
        df_c["Artigo_clean"] = (
            df_c[artigo_col].fillna("").astype(str).str.strip()
            if artigo_col else ""
        )
        df_c["Item_clean"] = (
            df_c[item_col].fillna("Sem Item").astype(str).str.strip()
            if item_col else "Sem Item"
        )
        df_c["Produto_cod"] = df_c["Artigo_clean"].str.slice(0, 4)

        parsed = (
            df_c[embarque_col].apply(parse_embarque)
            if embarque_col else [(None, None, None, None)] * len(df_c)
        )
        df_c["Chave_Crono"] = [p[0] for p in parsed]
        df_c["Chave_Mes"] = [p[1] for p in parsed]
        df_c["Embarque_MMYY"] = [p[2] for p in parsed]
        df_c["Embarque_MMYYQ"] = [p[3] for p in parsed]

        mask_pend_susp = df_c["Status_clean"].isin(["Pendente", "Suspensa"])
        mask_atrasado = (
            mask_pend_susp
            & df_c["Chave_Crono"].notna()
            & (df_c["Chave_Crono"] < ref_chave_crono)
        )

        # Indicador 1: Atrasados por Artigo (A-Z)
        ind1 = (
            df_c[mask_atrasado]
            .groupby(["Loja", "Artigo_clean"], as_index=False)["Pecas_num"]
            .sum()
            .rename(columns={"Artigo_clean": "Artigo", "Pecas_num": "Pecas_Atrasadas"})
            .sort_values(["Loja", "Artigo"], ascending=[True, True])
        )

        # Indicador 2: Soma das peças com embarques atrasados agrupadas com quinzena (não alterar)
        ind2 = (
            df_c[mask_atrasado & df_c["Embarque_MMYYQ"].notna()]
            .groupby(["Loja", "Chave_Crono", "Embarque_MMYYQ"], as_index=False)["Pecas_num"]
            .sum()
            .rename(columns={"Pecas_num": "Pecas_Atrasadas"})
            .sort_values(["Loja", "Chave_Crono"], ascending=[True, True])
        )

        # Indicador 6: Aguardando faturamento (Pendente ou Suspensa) por Produto, Item e MMYY
        ind6 = (
            df_c[mask_pend_susp & df_c["Embarque_MMYY"].notna() & df_c["Chave_Mes"].notna()]
            .groupby(["Loja", "Produto_cod", "Item_clean", "Chave_Mes", "Embarque_MMYY"], as_index=False)["Pecas_num"]
            .sum()
            .rename(columns={"Produto_cod": "Produto", "Item_clean": "Item", "Pecas_num": "Pecas_Aguardando"})
            .sort_values(["Loja", "Embarque_MMYY", "Pecas_Aguardando"], ascending=[True, True, False])
        )
        produtos_ind6 = sorted([p for p in ind6["Produto"].unique().tolist() if p])

        # Pendente para Indicador 5: Status "Pendente" ou "Suspensa" por Loja e Produto (4 primeiros chars de Artigo)
        if cnpj_col:
            df_c_pend = df_c[mask_pend_susp].copy()
            df_c_pend["Loja_Cnpj"] = df_c_pend[cnpj_col].apply(
                lambda v: map_loja_from_cnpj_or_pv(cnpj_val=v, pv_val=None)
            )
            df_c_pend = df_c_pend[df_c_pend["Loja_Cnpj"].notna()]
            ind5_pendente = (
                df_c_pend.groupby(["Loja_Cnpj", "Produto_cod"], as_index=False)["Pecas_num"]
                .sum()
                .rename(columns={"Loja_Cnpj": "Loja", "Produto_cod": "Produto", "Pecas_num": "Pendente"})
            )
        else:
            ind5_pendente = (
                df_c[mask_pend_susp]
                .groupby(["Loja", "Produto_cod"], as_index=False)["Pecas_num"]
                .sum()
                .rename(columns={"Produto_cod": "Produto", "Pecas_num": "Pendente"})
            )

        # Indicador 8: Peças canceladas da coleção atual por Motivo, Produto (4 chars de Artigo), Artigo e Loja (via Cnpj)
        if cnpj_col and colecao_col_c and colecoes_atuais_norm:
            df_c_canc = df_c.copy()
            df_c_canc["Loja_Canc"] = df_c_canc[cnpj_col].apply(
                lambda v: map_loja_from_cnpj_or_pv(cnpj_val=v, pv_val=None)
            )
            df_c_canc["Colecao_norm"] = df_c_canc[colecao_col_c].apply(_norm_str)
            df_c_canc["Status_norm"] = (
                df_c_canc[status_col].apply(_norm_str) if status_col else ""
            )
            df_c_canc["Motivo_clean"] = (
                df_c_canc[motivo_col_c].fillna("Sem Motivo").astype(str).str.strip()
                if motivo_col_c else "Sem Motivo"
            )
            df_c_canc["Motivo_clean"] = df_c_canc["Motivo_clean"].replace("", "Sem Motivo")
            df_c_canc["Artigo_ind8"] = df_c_canc["Artigo_clean"].replace("", "Sem Artigo")
            df_c_canc["Produto_ind8"] = df_c_canc["Artigo_clean"].str.slice(0, 4).replace("", "Sem Produto")

            mask_canc = (
                df_c_canc["Loja_Canc"].notna()
                & df_c_canc["Colecao_norm"].isin(colecoes_atuais_norm)
                & df_c_canc["Status_norm"].str.contains("cancel", na=False)
            )
            ind8 = (
                df_c_canc[mask_canc]
                .groupby(["Loja_Canc", "Produto_ind8", "Artigo_ind8", "Motivo_clean"], as_index=False)["Pecas_num"]
                .sum()
                .rename(columns={
                    "Loja_Canc": "Loja",
                    "Produto_ind8": "Produto",
                    "Artigo_ind8": "Artigo",
                    "Motivo_clean": "Motivo",
                    "Pecas_num": "Pecas_Canceladas",
                })
            )
            produtos_ind8 = sorted([p for p in ind8["Produto"].unique().tolist() if p])
            artigos_ind8 = sorted([a for a in ind8["Artigo"].unique().tolist() if a])
        else:
            ind8 = pd.DataFrame(columns=["Loja", "Produto", "Artigo", "Motivo", "Pecas_Canceladas"])
            produtos_ind8 = []
            artigos_ind8 = []
    else:
        ind1 = pd.DataFrame(columns=["Loja", "Artigo", "Pecas_Atrasadas"])
        ind2 = pd.DataFrame(columns=["Loja", "Chave_Crono", "Embarque_MMYYQ", "Pecas_Atrasadas"])
        ind6 = pd.DataFrame(columns=["Loja", "Produto", "Item", "Chave_Mes", "Embarque_MMYY", "Pecas_Aguardando"])
        ind5_pendente = pd.DataFrame(columns=["Loja", "Produto", "Pendente"])
        ind8 = pd.DataFrame(columns=["Loja", "Produto", "Artigo", "Motivo", "Pecas_Canceladas"])
        produtos_ind6 = []
        produtos_ind8 = []
        artigos_ind8 = []

    del df_c
    gc.collect()

    # --- 2. Estoque.xlsx (Estoque Físico e Estoque em Trânsito para Indicador 5) ---
    df_est = load_excel_safe(path_estoque)

    if not df_est.empty:
        pv_col_e = find_col(df_est, ["Ponto Venda Cód", "Ponto Venda Cod"])
        cnpj_col_e = find_col(df_est, ["Cnpj", "CNPJ"])
        artigo_col_e = find_col(df_est, ["Artigo"])
        est_fis_col = find_col(df_est, ["Estoque Físico", "Estoque Fisico"])
        est_tra_col = find_col(df_est, ["Estoque em Trânsito", "Estoque em Transito"])

        df_est["Loja"] = [
            map_loja_from_cnpj_or_pv(
                cnpj_val=df_est[cnpj_col_e].iloc[i] if cnpj_col_e else None,
                pv_val=df_est[pv_col_e].iloc[i] if pv_col_e else None,
            )
            for i in range(len(df_est))
        ]
        df_est = df_est[df_est["Loja"].notna()].copy()

        df_est["Produto"] = (
            df_est[artigo_col_e].astype(str).str.strip().str.slice(0, 4)
            if artigo_col_e else ""
        )
        df_est["Estoque_Fisico"] = (
            pd.to_numeric(df_est[est_fis_col], errors="coerce").fillna(0.0)
            if est_fis_col else 0.0
        )
        df_est["Estoque_Transito"] = (
            pd.to_numeric(df_est[est_tra_col], errors="coerce").fillna(0.0)
            if est_tra_col else 0.0
        )

        ind5_estoque = (
            df_est.groupby(["Loja", "Produto"], as_index=False)[["Estoque_Fisico", "Estoque_Transito"]]
            .sum()
        )
    else:
        ind5_estoque = pd.DataFrame(columns=["Loja", "Produto", "Estoque_Fisico", "Estoque_Transito"])

    del df_est
    gc.collect()

    # --- 3. Relatorio_Final_Sem_Vendas.xlsx (Indicadores 3 e 4) ---
    df_sv = load_excel_safe(path_sem_vendas)

    if not df_sv.empty:
        loja_col_sv = find_col(df_sv, ["Loja"])
        dias_col_sv = find_col(df_sv, ["Dias sem venda"])
        data_uv_col_sv = find_col(df_sv, ["Data da última venda", "Data da ultima venda"])
        grupo_col_sv = find_col(df_sv, ["Grupo"])
        piramide_col_sv = find_col(df_sv, ["Pirâmide", "Piramide"])
        col_com_col_sv = find_col(df_sv, ["Col com"])
        colecao_col_sv = find_col(df_sv, ["Coleção", "Colecao"])
        estoque_col_sv = find_col(df_sv, ["Estoque Físico", "Estoque Fisico"])

        df_sv["Loja"] = df_sv[loja_col_sv].astype(str).str.strip() if loja_col_sv else ""
        df_sv = df_sv[df_sv["Loja"].isin(LOJAS_ORDEM)].copy()

        df_sv["Estoque_num"] = (
            pd.to_numeric(df_sv[estoque_col_sv], errors="coerce").fillna(0.0)
            if estoque_col_sv else 0.0
        )
        df_sv["Dias_num"] = (
            pd.to_numeric(df_sv[dias_col_sv], errors="coerce")
            if dias_col_sv else pd.Series([None] * len(df_sv), index=df_sv.index)
        )
        df_sv["Col_com"] = (
            df_sv[col_com_col_sv].fillna("Sem Classificação").astype(str).str.strip()
            if col_com_col_sv else "Sem Classificação"
        )
        df_sv["Colecao"] = (
            df_sv[colecao_col_sv].fillna("Sem Coleção").astype(str).str.strip()
            if colecao_col_sv else "Sem Coleção"
        )
        df_sv["Grupo"] = (
            df_sv[grupo_col_sv].fillna("Sem Grupo").astype(str).str.strip()
            if grupo_col_sv else "Sem Grupo"
        )
        df_sv["Piramide"] = (
            df_sv[piramide_col_sv].fillna("Sem Pirâmide").astype(str).str.strip()
            if piramide_col_sv else "Sem Pirâmide"
        )
        df_sv["Data_ult_venda"] = (
            df_sv[data_uv_col_sv].fillna("").astype(str).str.strip().str.lower()
            if data_uv_col_sv else ""
        )

        # Indicador 3: > 45 dias sem venda (desconsidera 999)
        mask_ind3 = (
            df_sv["Dias_num"].notna()
            & (df_sv["Dias_num"] != 999)
            & (df_sv["Dias_num"] > 45)
        )
        ind3 = (
            df_sv[mask_ind3]
            .groupby(["Loja", "Col_com", "Colecao", "Grupo"], as_index=False)["Estoque_num"]
            .sum()
            .rename(columns={"Estoque_num": "Estoque_Sem_Venda_45d"})
        )

        # Indicador 4: Data da última venda == "Sem venda"
        mask_ind4 = df_sv["Data_ult_venda"] == "sem venda"
        ind4 = (
            df_sv[mask_ind4]
            .groupby(["Loja", "Col_com", "Colecao", "Piramide"], as_index=False)["Estoque_num"]
            .sum()
            .rename(columns={"Estoque_num": "Estoque_Sem_Venda"})
        )

        colecoes_sv = sorted(
            set(ind3["Colecao"].dropna().unique()).union(set(ind4["Colecao"].dropna().unique()))
        )
    else:
        ind3 = pd.DataFrame(columns=["Loja", "Col_com", "Colecao", "Grupo", "Estoque_Sem_Venda_45d"])
        ind4 = pd.DataFrame(columns=["Loja", "Col_com", "Colecao", "Piramide", "Estoque_Sem_Venda"])
        colecoes_sv = []

    del df_sv
    gc.collect()

    # --- 4. Tab_vendas.xlsx (Indicadores 5 e 7 - SSS) ---
    df_v = load_excel_safe(path_vendas)

    if not df_v.empty:
        pv_col_v = find_col(df_v, ["Ponto Venda Cód", "Ponto Venda Cod"])
        cnpj_col_v = find_col(df_v, ["Cnpj", "CNPJ"])
        prod_cor_col = find_col(df_v, ["Produto/Cor"])
        grupo_col_v = find_col(df_v, ["Grupo"])
        genero_col_v = find_col(df_v, ["Gênero", "Genero"])
        negocio_col_v = find_col(df_v, ["Negócio", "Negocio"])
        desc_col_v = find_col(df_v, ["Produto"])
        ano_col_v = find_col(df_v, ["Ano"])
        mes_col_v = find_col(df_v, ["Mês", "Mes"])
        pecas_liq_col = find_col(df_v, ["Peças – Líquido", "Peças - Líquido", "Pecas - Liquido"])
        valor_liq_col = find_col(df_v, ["Venda – Valor Líquido", "Venda - Valor Líquido", "Venda - Valor Liquido"])

        df_v["Loja"] = [
            map_loja_from_cnpj_or_pv(
                cnpj_val=df_v[cnpj_col_v].iloc[i] if cnpj_col_v else None,
                pv_val=df_v[pv_col_v].iloc[i] if pv_col_v else None,
            )
            for i in range(len(df_v))
        ]
        df_v = df_v[df_v["Loja"].notna()].copy()

        df_v["Produto_cod"] = (
            df_v[prod_cor_col].astype(str).str.strip().str.slice(0, 4)
            if prod_cor_col else ""
        )
        df_v["Descricao_produto"] = (
            df_v[desc_col_v].fillna("Sem Descrição").astype(str).str.strip()
            if desc_col_v else "Sem Descrição"
        )
        df_v["Grupo"] = (
            df_v[grupo_col_v].fillna("Sem Grupo").astype(str).str.strip()
            if grupo_col_v else "Sem Grupo"
        )
        df_v["Genero"] = (
            df_v[genero_col_v].fillna("Sem Gênero").astype(str).str.strip()
            if genero_col_v else "Sem Gênero"
        )
        df_v["Negocio"] = (
            df_v[negocio_col_v].fillna("Sem Negócio").astype(str).str.strip()
            if negocio_col_v else "Sem Negócio"
        )
        df_v["Ano"] = (
            df_v[ano_col_v].apply(_clean_int_or_str)
            if ano_col_v else ""
        )
        df_v["Mes"] = (
            df_v[mes_col_v].apply(_clean_int_or_str)
            if mes_col_v else ""
        )
        df_v["Ano_num"] = df_v["Ano"].apply(_parse_ano_int)
        df_v["Mes_num"] = df_v["Mes"].apply(_parse_mes_num)

        df_v["Pecas_liq"] = (
            pd.to_numeric(df_v[pecas_liq_col], errors="coerce").fillna(0.0)
            if pecas_liq_col else 0.0
        )
        df_v["Valor_liq"] = (
            pd.to_numeric(df_v[valor_liq_col], errors="coerce").fillna(0.0)
            if valor_liq_col else 0.0
        )

        ind5 = (
            df_v.groupby(
                ["Loja", "Ano", "Mes", "Grupo", "Genero", "Negocio", "Produto_cod", "Descricao_produto"],
                as_index=False
            )[["Pecas_liq", "Valor_liq"]]
            .sum()
        )

        ind7_base = (
            df_v.groupby(
                ["Loja", "Produto_cod", "Negocio", "Grupo", "Genero", "Ano_num", "Ano", "Mes_num", "Mes"],
                as_index=False
            )[["Pecas_liq", "Valor_liq"]]
            .sum()
        )

        anos_v = sorted(
            [a for a in ind5["Ano"].unique().tolist() if a],
            key=lambda x: (0, int(x)) if x.isdigit() else (1, x),
            reverse=True
        )
        meses_v = sorted(
            [m for m in ind5["Mes"].unique().tolist() if m],
            key=lambda x: (0, _parse_mes_num(x) or 99, x)
        )
        grupos_v = sorted([g for g in ind5["Grupo"].unique().tolist() if g])
        generos_v = sorted([g for g in ind5["Genero"].unique().tolist() if g])
        negocios_v = sorted([n for n in ind5["Negocio"].unique().tolist() if n])
        produtos_ind7 = sorted([p for p in df_v["Produto_cod"].unique().tolist() if p])
    else:
        ind5 = pd.DataFrame(
            columns=["Loja", "Ano", "Mes", "Grupo", "Genero", "Negocio", "Produto_cod", "Descricao_produto", "Pecas_liq", "Valor_liq"]
        )
        ind7_base = pd.DataFrame(
            columns=["Loja", "Produto_cod", "Negocio", "Grupo", "Genero", "Ano_num", "Ano", "Mes_num", "Mes", "Pecas_liq", "Valor_liq"]
        )
        anos_v, meses_v, grupos_v, generos_v, negocios_v, produtos_ind7 = [], [], [], [], [], []

    del df_v
    gc.collect()

    return {
        "ind1": ind1.to_dict(orient="records"),
        "ind2": ind2.to_dict(orient="records"),
        "ind3": ind3.to_dict(orient="records"),
        "ind4": ind4.to_dict(orient="records"),
        "ind5": ind5.to_dict(orient="records"),
        "ind5_estoque": ind5_estoque.to_dict(orient="records"),
        "ind5_pendente": ind5_pendente.to_dict(orient="records"),
        "ind6": ind6.to_dict(orient="records"),
        "ind7_base": ind7_base.to_dict(orient="records"),
        "ind8": ind8.to_dict(orient="records"),
        "colecao_atual": colecao_atual_label,
        "filtros": {
            "lojas": ["Todas"] + LOJAS_ORDEM,
            "colecoes": ["Todas"] + colecoes_sv,
            "col_com": ["Todas", "Comercial", "Não Comercial"],
            "anos": ["Todos"] + anos_v,
            "meses": ["Todos"] + meses_v,
            "grupos": ["Todos"] + grupos_v,
            "generos": ["Todos"] + generos_v,
            "negocios": ["Todos"] + negocios_v,
            "produtos_ind6": ["Todos"] + produtos_ind6,
            "atrasado_ind6": ["Sim", "Não"],
            "produtos_ind7": ["Todos"] + produtos_ind7,
            "produtos_ind8": ["Todos"] + produtos_ind8,
            "artigos_ind8": ["Todos"] + artigos_ind8,
        },
        "ref_date": ref_date.strftime("%d/%m/%Y"),
    }


DATA_CACHE = build_datasets()


def _get_loja_permitida_sessao() -> str | None:
    """Retorna a loja fixa do usuário logado ou None se for SpainiAlves."""
    loja_sess = session.get("loja_permitida")
    if loja_sess:
        return loja_sess
    return resolver_loja_usuario(session.get("usuario"))


def _get_filtros_para_usuario(loja_permitida: str | None) -> dict:
    filtros = dict(DATA_CACHE["filtros"])
    if loja_permitida:
        filtros["lojas"] = [loja_permitida]
    else:
        filtros["lojas"] = ["Todas"] + LOJAS_ORDEM
    return filtros


def _get_multi_arg(param_name: str, default_all: str = "Todos") -> list[str]:
    """Lê múltiplos valores de query string e ignora 'Todos'."""
    vals = [v.strip() for v in request.args.getlist(param_name) if v and v.strip()]
    if not vals or default_all in vals:
        return []
    return vals


@app.route("/login", methods=["GET", "POST"])
def login():
    erro = None
    if request.method == "POST":
        user = request.form.get("username", "").strip()
        pwd = request.form.get("password", "").strip()

        valid_users = get_valid_users()
        if user not in valid_users:
            valid_users = get_valid_users(force_reload=True)

        if user in valid_users and valid_users[user] == pwd:
            session["logged_in"] = True
            session["usuario"] = user
            session["loja_permitida"] = resolver_loja_usuario(user)
            return redirect(url_for("index"))

        erro = "Usuário ou senha inválidos."
    return render_template("login.html", erro=erro)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
@login_required
def index():
    ref_date = get_ref_date()
    loja_permitida = _get_loja_permitida_sessao()
    return render_template(
        "dashboard.html",
        filtros=_get_filtros_para_usuario(loja_permitida),
        loja_permitida=loja_permitida or "",
        usuario_logado=session.get("usuario", ""),
        ref_date=ref_date.strftime("%d/%m/%Y"),
    )


@app.route("/api/dados")
@login_required
def api_dados():
    ref_date = get_ref_date()
    ref_chave_crono = get_ref_chave_crono(ref_date)
    ref_chave_mes = get_ref_chave_mes(ref_date)

    loja_permitida = _get_loja_permitida_sessao()
    loja_solicitada = request.args.get("loja", "Todas")
    loja = loja_permitida if loja_permitida else loja_solicitada

    i3_col_com = request.args.get("i3_col_com", "Todas")
    i3_colecao = request.args.get("i3_colecao", "Todas")

    i4_col_com = request.args.get("i4_col_com", "Todas")
    i4_colecao = request.args.get("i4_colecao", "Todas")

    i5_ano = request.args.get("i5_ano", "Todos")
    i5_mes = request.args.get("i5_mes", "Todos")
    i5_grupo = request.args.get("i5_grupo", "Todos")
    i5_genero = request.args.get("i5_genero", "Todos")
    i5_negocio = request.args.get("i5_negocio", "Todos")
    i5_metrica = request.args.get("i5_metrica", "pecas")

    i6_produtos = _get_multi_arg("i6_produto", "Todos")
    i6_atrasados = _get_multi_arg("i6_atrasado", "Todos")

    i7_produto = request.args.get("i7_produto", "Todos").strip()
    i7_negocio = request.args.get("i7_negocio", "Todos")
    i7_grupo = request.args.get("i7_grupo", "Todos")
    i7_ano = request.args.get("i7_ano", "Todos")
    i7_mes = request.args.get("i7_mes", "Todos")
    i7_metrica = request.args.get("i7_metrica", "pecas")

    i8_produtos = _get_multi_arg("i8_produto", "Todos")
    i8_artigos = _get_multi_arg("i8_artigo", "Todos")

    # Indicador 1
    r1 = [x for x in DATA_CACHE["ind1"] if loja == "Todas" or x["Loja"] == loja]
    agg1 = {}
    for x in r1:
        agg1[x["Artigo"]] = agg1.get(x["Artigo"], 0.0) + x["Pecas_Atrasadas"]
    res1 = [
        {"Artigo": k, "Pecas_Atrasadas": round(v, 2)}
        for k, v in sorted(agg1.items(), key=lambda item: item[0])
        if v > 0
    ]

    # Indicador 2 (inalterado na regra de dados)
    r2 = [
        x for x in DATA_CACHE["ind2"]
        if (loja == "Todas" or x["Loja"] == loja)
        and x["Chave_Crono"] < ref_chave_crono
    ]
    agg2 = {}
    for x in r2:
        chave_item = (x["Chave_Crono"], x["Embarque_MMYYQ"])
        agg2[chave_item] = agg2.get(chave_item, 0.0) + x["Pecas_Atrasadas"]
    res2 = [
        {"Embarque": k[1], "Pecas_Atrasadas": round(v, 2)}
        for k, v in sorted(agg2.items(), key=lambda item: item[0][0])
        if v > 0
    ]

    # Indicador 3
    r3 = [
        x for x in DATA_CACHE["ind3"]
        if (loja == "Todas" or x["Loja"] == loja)
        and (i3_col_com == "Todas" or x["Col_com"] == i3_col_com)
        and (i3_colecao == "Todas" or x["Colecao"] == i3_colecao)
    ]
    agg3 = {}
    for x in r3:
        agg3[x["Grupo"]] = agg3.get(x["Grupo"], 0.0) + x["Estoque_Sem_Venda_45d"]
    res3 = [
        {"Grupo": k, "Estoque": round(v, 2)}
        for k, v in sorted(agg3.items(), key=lambda item: item[1], reverse=True)
        if v > 0
    ]

    # Indicador 4
    r4 = [
        x for x in DATA_CACHE["ind4"]
        if (loja == "Todas" or x["Loja"] == loja)
        and (i4_col_com == "Todas" or x["Col_com"] == i4_col_com)
        and (i4_colecao == "Todas" or x["Colecao"] == i4_colecao)
    ]
    agg4 = {}
    for x in r4:
        agg4[x["Piramide"]] = agg4.get(x["Piramide"], 0.0) + x["Estoque_Sem_Venda"]
    res4 = [
        {"Piramide": k, "Estoque": round(v, 2)}
        for k, v in sorted(agg4.items(), key=lambda item: item[1], reverse=True)
        if v > 0
    ]

    # Indicador 5
    r5 = [
        x for x in DATA_CACHE["ind5"]
        if (loja == "Todas" or x["Loja"] == loja)
        and (i5_ano == "Todos" or x["Ano"] == i5_ano)
        and (i5_mes == "Todos" or x["Mes"] == i5_mes)
        and (i5_grupo == "Todos" or x["Grupo"] == i5_grupo)
        and (i5_genero == "Todos" or x["Genero"] == i5_genero)
        and (i5_negocio == "Todos" or x["Negocio"] == i5_negocio)
    ]
    agg5 = {}
    campo_v = "Pecas_liq" if i5_metrica == "pecas" else "Valor_liq"
    for x in r5:
        chave = (x["Produto_cod"], x["Descricao_produto"])
        agg5[chave] = agg5.get(chave, 0.0) + x[campo_v]

    # Estoque Físico e Estoque em Trânsito por Produto (respeitando a loja selecionada)
    est_por_prod = {}
    for x in DATA_CACHE["ind5_estoque"]:
        if loja == "Todas" or x["Loja"] == loja:
            prod = x["Produto"]
            if prod not in est_por_prod:
                est_por_prod[prod] = {"fisico": 0.0, "transito": 0.0}
            est_por_prod[prod]["fisico"] += x["Estoque_Fisico"]
            est_por_prod[prod]["transito"] += x["Estoque_Transito"]

    # Pendente por Produto (respeitando a loja selecionada)
    pend_por_prod = {}
    for x in DATA_CACHE["ind5_pendente"]:
        if loja == "Todas" or x["Loja"] == loja:
            prod = x["Produto"]
            pend_por_prod[prod] = pend_por_prod.get(prod, 0.0) + x["Pendente"]

    top15_sorted = sorted(agg5.items(), key=lambda item: item[1], reverse=True)[:15]
    res5 = [
        {
            "Classificacao": f"{idx}º",
            "Produto": cod,
            "Descricao": desc,
            "Valor": round(val, 2),
            "Estoque_Fisico": round(est_por_prod.get(cod, {}).get("fisico", 0.0), 2),
            "Estoque_Transito": round(est_por_prod.get(cod, {}).get("transito", 0.0), 2),
            "Pendente": round(pend_por_prod.get(cod, 0.0), 2),
        }
        for idx, ((cod, desc), val) in enumerate(top15_sorted, start=1)
        if val > 0
    ]

    # Indicador 6: atrasado somente quando Chave_Mes < ref_chave_mes (mês passado para trás)
    r6 = [
        x for x in DATA_CACHE["ind6"]
        if (loja == "Todas" or x["Loja"] == loja)
        and (not i6_produtos or x["Produto"] in i6_produtos)
    ]
    agg6 = {}
    for x in r6:
        chave = (x["Produto"], x["Item"], x["Embarque_MMYY"], int(x["Chave_Mes"]))
        agg6[chave] = agg6.get(chave, 0.0) + x["Pecas_Aguardando"]

    res6 = []
    for (prod, item_nome, emb, c_mes), val in sorted(agg6.items(), key=lambda item: (item[0][2], -item[1])):
        if val <= 0:
            continue
        is_atrasado = bool(c_mes < ref_chave_mes)
        rotulo_atrasado = "Sim" if is_atrasado else "Não"
        if i6_atrasados and rotulo_atrasado not in i6_atrasados:
            continue
        res6.append({
            "Produto": prod,
            "Item": item_nome,
            "Embarque": emb,
            "Pecas_Aguardando": round(val, 2),
            "Atrasado": is_atrasado,
        })

    # Indicador 7: SSS (Same Store Sales / Same Period Prior Year por Gênero e filtros)
    filtro_prod_4 = i7_produto[:4].upper() if i7_produto and i7_produto != "Todos" else "Todos"
    mes_alvo_num = _parse_mes_num(i7_mes) if i7_mes != "Todos" else None
    ano_alvo_num = _parse_ano_int(i7_ano) if i7_ano != "Todos" else None

    r7_base = [
        x for x in DATA_CACHE["ind7_base"]
        if (loja == "Todas" or x["Loja"] == loja)
        and (filtro_prod_4 == "Todos" or x["Produto_cod"].upper() == filtro_prod_4)
        and (i7_negocio == "Todos" or x["Negocio"] == i7_negocio)
        and (i7_grupo == "Todos" or x["Grupo"] == i7_grupo)
        and x["Ano_num"] is not None
    ]

    if mes_alvo_num is not None:
        r7_base = [x for x in r7_base if x["Mes_num"] == mes_alvo_num]

    anos_disponiveis = sorted({x["Ano_num"] for x in r7_base if x["Ano_num"] is not None})
    if ano_alvo_num is not None:
        anos_atual = {ano_alvo_num}
        anos_sss = {ano_alvo_num - 1}
    elif anos_disponiveis:
        max_ano = max(anos_disponiveis)
        anos_atual = {max_ano}
        anos_sss = {max_ano - 1}
    else:
        anos_atual = set()
        anos_sss = set()

    mes_labels_map = {}
    for x in r7_base:
        if x["Mes_num"] is not None and x["Mes"]:
            mes_labels_map[x["Mes_num"]] = x["Mes"]

    meses_no_recorte = [x["Mes_num"] for x in r7_base if x["Mes_num"] is not None]
    periodo_sss_label = _format_periodo_label(anos_sss, meses_no_recorte, mes_labels_map)
    periodo_filtrado_label = _format_periodo_label(anos_atual, meses_no_recorte, mes_labels_map)

    campo_i7 = "Pecas_liq" if i7_metrica == "pecas" else "Valor_liq"
    sss_por_genero = {}
    atual_por_genero = {}

    for x in r7_base:
        gen = x["Genero"] or "Sem Gênero"
        val = float(x[campo_i7] or 0.0)
        if x["Ano_num"] in anos_sss:
            sss_por_genero[gen] = sss_por_genero.get(gen, 0.0) + val
        if x["Ano_num"] in anos_atual:
            atual_por_genero[gen] = atual_por_genero.get(gen, 0.0) + val

    todos_generos_i7 = sorted(set(sss_por_genero.keys()).union(set(atual_por_genero.keys())))
    res7 = []
    for gen in todos_generos_i7:
        v_sss = round(sss_por_genero.get(gen, 0.0), 2)
        v_atual = round(atual_por_genero.get(gen, 0.0), 2)
        if v_sss != 0:
            variacao_pct = round(((v_atual - v_sss) / abs(v_sss)) * 100.0, 2)
        else:
            variacao_pct = 100.0 if v_atual > 0 else (-100.0 if v_atual < 0 else 0.0)

        res7.append({
            "Genero": gen,
            "Periodo_sss": periodo_sss_label,
            "Periodo_filtrado": periodo_filtrado_label,
            "Valor_sss": v_sss,
            "Valor_filtrado": v_atual,
            "Variacao_pct": variacao_pct,
        })

    res7.sort(key=lambda item: item["Valor_filtrado"], reverse=True)

    # Indicador 8: Cancelamentos de Pedidos da coleção atual por Motivo (com filtros de Produto e Artigo)
    r8 = [
        x for x in DATA_CACHE["ind8"]
        if (loja == "Todas" or x["Loja"] == loja)
        and (not i8_produtos or x["Produto"] in i8_produtos)
        and (not i8_artigos or x["Artigo"] in i8_artigos)
    ]
    agg8 = {}
    for x in r8:
        agg8[x["Motivo"]] = agg8.get(x["Motivo"], 0.0) + x["Pecas_Canceladas"]
    res8 = [
        {"Motivo": k, "Pecas_Canceladas": round(v, 2)}
        for k, v in sorted(agg8.items(), key=lambda item: item[1], reverse=True)
        if v > 0
    ]

    totais = {
        "ind1": round(sum(item["Pecas_Atrasadas"] for item in res1), 2),
        "ind2": round(sum(item["Pecas_Atrasadas"] for item in res2), 2),
        "ind3": round(sum(item["Estoque"] for item in res3), 2),
        "ind4": round(sum(item["Estoque"] for item in res4), 2),
        "ind5": round(sum(item["Valor"] for item in res5), 2),
        "ind6": round(sum(item["Pecas_Aguardando"] for item in res6), 2),
        "ind7_sss": round(sum(item["Valor_sss"] for item in res7), 2),
        "ind7_filtrado": round(sum(item["Valor_filtrado"] for item in res7), 2),
        "ind8": round(sum(item["Pecas_Canceladas"] for item in res8), 2),
    }

    return jsonify({
        "ind1": res1,
        "ind2": res2,
        "ind3": res3,
        "ind4": res4,
        "ind5": res5,
        "ind6": res6,
        "ind7": res7,
        "ind8": res8,
        "colecao_atual": DATA_CACHE.get("colecao_atual", ""),
        "totais": totais,
    })


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)