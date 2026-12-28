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

import openpyxl
from flask import (
    Flask,
    abort,
    jsonify,
    redirect,
    render_template,
    request,
    send_from_directory,
    session,
    url_for,
)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "spaini-alves-dash-chave-secreta")

# Link de exportação XLSX da planilha Usuarios_App.xlsx no Google Drive
DEFAULT_USERS_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1Xl9X1r42BC6dy403732MqDqE-bHxufhl/export?format=xlsx"
)
USERS_SHEET_URL = os.environ.get("USERS_SHEET_URL", DEFAULT_USERS_URL)

BASE_DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")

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
_IMAGE_URL_CACHE = {}
_DATA_CACHE = None


def get_ref_date() -> date:
    try:
        return datetime.now(ZoneInfo("America/Campo_Grande")).date()
    except Exception:
        return date.today()


def get_ref_chave_crono(ref_date: date | None = None) -> int:
    d = ref_date or get_ref_date()
    quinzena = 1 if d.day < 15 else 2
    return (d.year % 100) * 10000 + d.month * 100 + quinzena


def get_ref_chave_mes(ref_date: date | None = None) -> int:
    d = ref_date or get_ref_date()
    return (d.year % 100) * 100 + d.month


def _norm_str(val) -> str:
    if val is None:
        return ""
    txt = unicodedata.normalize("NFKD", str(val))
    txt = "".join(ch for ch in txt if not unicodedata.combining(ch))
    txt = txt.replace("–", "-").replace("—", "-")
    return " ".join(txt.strip().lower().split())


def _find_header_idx(headers: list[str], candidates: list[str]) -> int | None:
    norm_map = {_norm_str(h): idx for idx, h in enumerate(headers) if h is not None}
    for cand in candidates:
        key = _norm_str(cand)
        if key in norm_map:
            return norm_map[key]
    return None


def iter_excel_rows(path: str):
    """
    Lê planilhas .xlsx em modo streaming (read_only=True), sem carregar
    a árvore XML completa na memória RAM.
    """
    if not os.path.exists(path):
        print(f"[AVISO] Arquivo não encontrado: {path}")
        return

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        if not header_row:
            return
        headers = [str(c).strip() if c is not None else "" for c in header_row]
        yield headers
        for row in rows_iter:
            yield row
    finally:
        wb.close()


def _cell(row: tuple, idx: int | None):
    if idx is None or idx >= len(row):
        return None
    return row[idx]


def norm_digits(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if re.match(r"^\d+\.0$", s):
        s = s[:-2]
    return re.sub(r"\D+", "", s)


def map_loja_from_cnpj_or_pv(cnpj_val=None, pv_val=None) -> str | None:
    c = norm_digits(cnpj_val)
    if c and c in CNPJ_TO_LOJA:
        return CNPJ_TO_LOJA[c]

    if pv_val is not None:
        s = str(pv_val).strip()
        if s:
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


def resolver_loja_oficial(val) -> str | None:
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    s_norm = _norm_str(s)
    for loja in LOJAS_ORDEM:
        if _norm_str(loja) == s_norm:
            return loja
    mapeada = map_loja_from_cnpj_or_pv(cnpj_val=s, pv_val=s)
    if mapeada:
        return mapeada
    if "14" in s_norm and "julho" in s_norm:
        return "14 Julho"
    if "cg" in s_norm or "campo grande" in s_norm:
        return "Shop CG"
    if "avenida" in s_norm or "dourados" in s_norm:
        return "Avenida"
    if "ns" in s_norm or "norte sul" in s_norm:
        return "NS"
    if "weimar" in s_norm:
        return "Weimar"
    return s


def resolver_loja_usuario(username: str | None) -> str | None:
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
        if u_norm in {
            _norm_str(item["loja"]),
            _norm_str(item["id_pv"]),
            _norm_str(item["ponto_venda"]),
            _norm_str(item["companhia"]),
        }:
            return item["loja"]
    return None


def parse_embarque(val):
    if val is None:
        return None, None, None, None
    s = str(val).strip()
    if not s:
        return None, None, None, None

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
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def _to_float(val, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("R$", "").replace(" ", "")
    if not s:
        return default
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return default


def _parse_float_or_none(val) -> float | None:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("R$", "").replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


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
    if val is None:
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
    return MES_NOME_TO_NUM.get(key[:3])


def _format_periodo_label(anos_set: set[int], meses_nums: list[int], mes_labels_map: dict[int, str]) -> str:
    anos_ord = sorted(anos_set)
    ano_txt = ", ".join(str(a) for a in anos_ord) if anos_ord else "Todos"
    if not meses_nums:
        return f"Todos/{ano_txt}"
    mes_txt = ", ".join(mes_labels_map.get(m, f"{m:02d}") for m in sorted(set(meses_nums)))
    return f"{mes_txt}/{ano_txt}"


def _parse_date_obj(val) -> date | None:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%d/%m/%y"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def _format_data_br(val) -> str:
    d = _parse_date_obj(val)
    if d is not None:
        return d.strftime("%d/%m/%Y")
    return "" if val is None else str(val).strip()


def get_product_image_url(artigo_cor: str, data_dir: str) -> str:
    """
    Retorna a URL leve (/data-img/<arquivo.png>) em vez de carregar imagens
    de 300-600 KB em Base64 na RAM e no JSON.
    """
    cod = str(artigo_cor or "").strip()
    if not cod:
        return ""

    cache_key = cod.upper()
    if cache_key in _IMAGE_URL_CACHE:
        return _IMAGE_URL_CACHE[cache_key]

    found_name = None
    for cand in (f"{cod}.png", f"{cod.upper()}.png", f"{cod.lower()}.png"):
        if os.path.isfile(os.path.join(data_dir, cand)):
            found_name = cand
            break

    if not found_name and os.path.isdir(data_dir):
        target_name = f"{_norm_str(cod)}.png"
        try:
            for fname in os.listdir(data_dir):
                if fname.lower().endswith(".png") and _norm_str(fname) == target_name:
                    found_name = fname
                    break
        except OSError:
            pass

    url = f"/data-img/{found_name}" if found_name else ""
    _IMAGE_URL_CACHE[cache_key] = url
    return url


def get_valid_users(force_reload: bool = False) -> dict[str, str]:
    now = time.time()
    if not force_reload and _USERS_CACHE["data"] and now < _USERS_CACHE["expires_at"]:
        return _USERS_CACHE["data"]

    try:
        req = urllib.request.Request(USERS_SHEET_URL, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            raw_bytes = resp.read()

        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        try:
            ws = wb.active
            rows_iter = ws.iter_rows(values_only=True)
            header_row = next(rows_iter, None)
            if not header_row:
                raise ValueError("Planilha de usuários vazia.")
            headers = [str(c).strip() if c is not None else "" for c in header_row]
            idx_user = _find_header_idx(headers, ["Usuário", "Usuario"])
            idx_pass = _find_header_idx(headers, ["Senha"])
            if idx_user is None or idx_pass is None:
                raise ValueError("Colunas 'Usuário' e 'Senha' não encontradas na planilha.")

            users_dict = {}
            for row in rows_iter:
                u_raw = _cell(row, idx_user)
                p_raw = _cell(row, idx_pass)
                if u_raw is None or p_raw is None:
                    continue
                u = str(u_raw).strip()
                p = _clean_int_or_str(p_raw)
                if u and p:
                    users_dict[u] = p
        finally:
            wb.close()

        del raw_bytes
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


def build_datasets():
    ref_date = get_ref_date()
    ref_chave_crono = get_ref_chave_crono(ref_date)

    path_consolidado = os.path.join(BASE_DATA_DIR, "Relatorio_Consolidado_Geral.xlsx")
    path_sem_vendas = os.path.join(BASE_DATA_DIR, "Relatorio_Final_Sem_Vendas.xlsx")
    path_vendas = os.path.join(BASE_DATA_DIR, "Tab_vendas.xlsx")
    path_estoque = os.path.join(BASE_DATA_DIR, "Estoque.xlsx")
    path_colecao_atual = os.path.join(BASE_DATA_DIR, "Colecao_atual.xlsx")
    path_escuta = os.path.join(BASE_DATA_DIR, "Escuta_de_campo_produtos.xlsx")
    path_dados_ate = os.path.join(BASE_DATA_DIR, "Dados_até.xlsx")

    # --- 0A. Dados_até.xlsx ---
    dados_ate_str = ref_date.strftime("%d/%m/%Y")
    rows_ate = iter_excel_rows(path_dados_ate)
    headers_ate = next(rows_ate, None)
    if headers_ate:
        idx_dt_ate = _find_header_idx(headers_ate, ["Data", "Dados até", "Dados ate"])
        datas_validas = []
        fallback_txt = None
        for row in rows_ate:
            val = _cell(row, idx_dt_ate)
            d = _parse_date_obj(val)
            if d is not None:
                datas_validas.append(d)
            elif val is not None and not fallback_txt and str(val).strip():
                fallback_txt = str(val).strip()
        if datas_validas:
            dados_ate_str = max(datas_validas).strftime("%d/%m/%Y")
        elif fallback_txt:
            dados_ate_str = fallback_txt

    # --- 0B. Colecao_atual.xlsx ---
    colecoes_atuais_norm = set()
    colecao_atual_label = ""
    rows_col = iter_excel_rows(path_colecao_atual)
    headers_col = next(rows_col, None)
    if headers_col:
        idx_col = _find_header_idx(headers_col, ["Coleção", "Colecao"])
        labels_encontrados = []
        for row in rows_col:
            val = _cell(row, idx_col)
            if val is None:
                continue
            txt = str(val).strip()
            norm_v = _norm_str(txt)
            if norm_v:
                colecoes_atuais_norm.add(norm_v)
                if txt not in labels_encontrados:
                    labels_encontrados.append(txt)
        colecao_atual_label = ", ".join(labels_encontrados)

    # --- 1. Relatorio_Consolidado_Geral.xlsx (Streaming) ---
    agg_ind1 = {}
    agg_ind2 = {}
    agg_ind6 = {}
    agg_ind5_pend = {}
    agg_ind8 = {}
    produtos_ind6_set = set()
    produtos_ind8_set = set()
    artigos_ind8_set = set()

    rows_c = iter_excel_rows(path_consolidado)
    headers_c = next(rows_c, None)
    if headers_c:
        idx_cnpj = _find_header_idx(headers_c, ["Cnpj", "CNPJ"])
        idx_pv = _find_header_idx(headers_c, ["Ponto Venda Cód", "Ponto Venda Cod"])
        idx_pecas = _find_header_idx(headers_c, ["Peças", "Pecas"])
        idx_artigo = _find_header_idx(headers_c, ["Artigo"])
        idx_item = _find_header_idx(headers_c, ["Item"])
        idx_embarque = _find_header_idx(headers_c, ["Embarque"])
        idx_status = _find_header_idx(headers_c, ["Status"])
        idx_colecao_c = _find_header_idx(headers_c, ["Coleção", "Colecao"])
        idx_motivo_c = _find_header_idx(headers_c, ["Motivo"])

        for row in rows_c:
            cnpj_val = _cell(row, idx_cnpj)
            pv_val = _cell(row, idx_pv)
            loja = map_loja_from_cnpj_or_pv(cnpj_val, pv_val)
            loja_cnpj = map_loja_from_cnpj_or_pv(cnpj_val, None) if idx_cnpj is not None else loja

            if not loja and not loja_cnpj:
                continue

            pecas = _to_float(_cell(row, idx_pecas), 0.0)
            status_raw = _cell(row, idx_status)
            status_str = str(status_raw).strip() if status_raw is not None else ""
            status_cap = status_str.capitalize()
            status_norm = _norm_str(status_str)

            artigo_raw = _cell(row, idx_artigo)
            artigo_clean = str(artigo_raw).strip() if artigo_raw is not None else ""
            produto_cod = artigo_clean[:4]

            item_raw = _cell(row, idx_item)
            item_clean = str(item_raw).strip() if (item_raw is not None and str(item_raw).strip()) else "Sem Item"

            chave_crono, chave_mes, mmyy, mmyyq = parse_embarque(_cell(row, idx_embarque))
            is_pend_susp = status_cap in ("Pendente", "Suspensa")

            if loja and is_pend_susp:
                is_atrasado = bool(chave_crono is not None and chave_crono < ref_chave_crono)

                if is_atrasado:
                    k1 = (loja, artigo_clean)
                    agg_ind1[k1] = agg_ind1.get(k1, 0.0) + pecas

                    if mmyyq is not None:
                        k2 = (loja, chave_crono, mmyyq)
                        agg_ind2[k2] = agg_ind2.get(k2, 0.0) + pecas

                if mmyy is not None and chave_mes is not None:
                    k6 = (loja, produto_cod, item_clean, chave_mes, mmyy, is_atrasado)
                    agg_ind6[k6] = agg_ind6.get(k6, 0.0) + pecas
                    if produto_cod:
                        produtos_ind6_set.add(produto_cod)

            if loja_cnpj and is_pend_susp:
                kp = (loja_cnpj, produto_cod)
                agg_ind5_pend[kp] = agg_ind5_pend.get(kp, 0.0) + pecas

            if loja_cnpj and idx_colecao_c is not None and colecoes_atuais_norm:
                col_norm = _norm_str(_cell(row, idx_colecao_c))
                if col_norm in colecoes_atuais_norm and "cancel" in status_norm:
                    mot_raw = _cell(row, idx_motivo_c)
                    mot_clean = str(mot_raw).strip() if (mot_raw is not None and str(mot_raw).strip()) else "Sem Motivo"
                    art_8 = artigo_clean if artigo_clean else "Sem Artigo"
                    prod_8 = produto_cod if produto_cod else "Sem Produto"

                    k8 = (loja_cnpj, prod_8, art_8, mot_clean)
                    agg_ind8[k8] = agg_ind8.get(k8, 0.0) + pecas
                    produtos_ind8_set.add(prod_8)
                    artigos_ind8_set.add(art_8)

    ind1 = [
        {"Loja": lj, "Artigo": art, "Pecas_Atrasadas": val}
        for (lj, art), val in sorted(agg_ind1.items(), key=lambda x: (x[0][0], x[0][1]))
    ]
    ind2 = [
        {"Loja": lj, "Chave_Crono": cc, "Embarque_MMYYQ": emb, "Pecas_Atrasadas": val}
        for (lj, cc, emb), val in sorted(agg_ind2.items(), key=lambda x: (x[0][0], x[0][1]))
    ]
    ind6 = [
        {
            "Loja": lj,
            "Produto": prod,
            "Item": itm,
            "Chave_Mes": cm,
            "Embarque_MMYY": emb,
            "Atrasado": atrasado,
            "Pecas_Aguardando": val,
        }
        for (lj, prod, itm, cm, emb, atrasado), val in sorted(
            agg_ind6.items(), key=lambda x: (x[0][0], x[0][4], -x[1])
        )
    ]
    ind5_pendente = [
        {"Loja": lj, "Produto": prod, "Pendente": val}
        for (lj, prod), val in agg_ind5_pend.items()
    ]
    ind8 = [
        {"Loja": lj, "Produto": prod, "Artigo": art, "Motivo": mot, "Pecas_Canceladas": val}
        for (lj, prod, art, mot), val in agg_ind8.items()
    ]
    produtos_ind6 = sorted(produtos_ind6_set)
    produtos_ind8 = sorted(produtos_ind8_set)
    artigos_ind8 = sorted(artigos_ind8_set)

    del agg_ind1, agg_ind2, agg_ind6, agg_ind5_pend, agg_ind8
    gc.collect()

    # --- 2. Estoque.xlsx (Streaming) ---
    agg_ind5_est = {}
    estoque_total_map = {}

    rows_e = iter_excel_rows(path_estoque)
    headers_e = next(rows_e, None)
    if headers_e:
        idx_loja_e = _find_header_idx(headers_e, ["Loja"])
        idx_pv_e = _find_header_idx(headers_e, ["Ponto Venda Cód", "Ponto Venda Cod"])
        idx_cnpj_e = _find_header_idx(headers_e, ["Cnpj", "CNPJ"])
        idx_art_e = _find_header_idx(headers_e, ["Artigo/cor", "Artigo/Cor", "Artigo"])
        idx_fis_e = _find_header_idx(headers_e, ["Estoque Físico", "Estoque Fisico"])
        idx_tra_e = _find_header_idx(headers_e, ["Estoque em Trânsito", "Estoque em Transito"])
        idx_tot_e = _find_header_idx(headers_e, ["Estoque Total", "Estoque total"])

        for row in rows_e:
            lj = resolver_loja_oficial(_cell(row, idx_loja_e)) if idx_loja_e is not None else None
            if not lj:
                lj = map_loja_from_cnpj_or_pv(_cell(row, idx_cnpj_e), _cell(row, idx_pv_e))
            if not lj:
                continue

            art_raw = _cell(row, idx_art_e)
            art_clean = str(art_raw).strip() if art_raw is not None else ""
            prod = art_clean[:4]
            fis = _to_float(_cell(row, idx_fis_e), 0.0)
            tra = _to_float(_cell(row, idx_tra_e), 0.0)

            ke = (lj, prod)
            if ke not in agg_ind5_est:
                agg_ind5_est[ke] = [0.0, 0.0]
            agg_ind5_est[ke][0] += fis
            agg_ind5_est[ke][1] += tra

            if idx_tot_e is not None and art_clean:
                tot_val = _to_float(_cell(row, idx_tot_e), 0.0)
                k_tot = (_norm_str(lj), _norm_str(art_clean))
                estoque_total_map[k_tot] = estoque_total_map.get(k_tot, 0.0) + tot_val

    ind5_estoque = [
        {"Loja": lj, "Produto": prod, "Estoque_Fisico": vals[0], "Estoque_Transito": vals[1]}
        for (lj, prod), vals in agg_ind5_est.items()
    ]
    del agg_ind5_est
    gc.collect()

    # --- 3. Relatorio_Final_Sem_Vendas.xlsx (Streaming) ---
    agg_ind3 = {}
    agg_ind4 = {}
    colecoes_sv_set = set()

    rows_sv = iter_excel_rows(path_sem_vendas)
    headers_sv = next(rows_sv, None)
    if headers_sv:
        idx_loja_sv = _find_header_idx(headers_sv, ["Loja"])
        idx_dias_sv = _find_header_idx(headers_sv, ["Dias sem venda"])
        idx_duv_sv = _find_header_idx(headers_sv, ["Data da última venda", "Data da ultima venda"])
        idx_grupo_sv = _find_header_idx(headers_sv, ["Grupo"])
        idx_pir_sv = _find_header_idx(headers_sv, ["Pirâmide", "Piramide"])
        idx_colcom_sv = _find_header_idx(headers_sv, ["Col com"])
        idx_col_sv = _find_header_idx(headers_sv, ["Coleção", "Colecao"])
        idx_est_sv = _find_header_idx(headers_sv, ["Estoque Físico", "Estoque Fisico"])

        for row in rows_sv:
            lj = resolver_loja_oficial(_cell(row, idx_loja_sv)) if idx_loja_sv is not None else None
            if not lj or lj not in LOJAS_ORDEM:
                continue

            est_num = _to_float(_cell(row, idx_est_sv), 0.0)
            dias_num = _parse_float_or_none(_cell(row, idx_dias_sv))

            cc_raw = _cell(row, idx_colcom_sv)
            col_com = str(cc_raw).strip() if (cc_raw is not None and str(cc_raw).strip()) else "Sem Classificação"

            col_raw = _cell(row, idx_col_sv)
            colecao = str(col_raw).strip() if (col_raw is not None and str(col_raw).strip()) else "Sem Coleção"

            grp_raw = _cell(row, idx_grupo_sv)
            grupo = str(grp_raw).strip() if (grp_raw is not None and str(grp_raw).strip()) else "Sem Grupo"

            pir_raw = _cell(row, idx_pir_sv)
            piramide = str(pir_raw).strip() if (pir_raw is not None and str(pir_raw).strip()) else "Sem Pirâmide"

            duv_raw = _cell(row, idx_duv_sv)
            duv = str(duv_raw).strip().lower() if duv_raw is not None else ""

            if dias_num is not None and dias_num != 999 and dias_num > 45:
                k3 = (lj, col_com, colecao, grupo)
                agg_ind3[k3] = agg_ind3.get(k3, 0.0) + est_num
                colecoes_sv_set.add(colecao)

            if duv == "sem venda":
                k4 = (lj, col_com, colecao, piramide)
                agg_ind4[k4] = agg_ind4.get(k4, 0.0) + est_num
                colecoes_sv_set.add(colecao)

    ind3 = [
        {"Loja": lj, "Col_com": cc, "Colecao": col, "Grupo": grp, "Estoque_Sem_Venda_45d": val}
        for (lj, cc, col, grp), val in agg_ind3.items()
    ]
    ind4 = [
        {"Loja": lj, "Col_com": cc, "Colecao": col, "Piramide": pir, "Estoque_Sem_Venda": val}
        for (lj, cc, col, pir), val in agg_ind4.items()
    ]
    colecoes_sv = sorted(colecoes_sv_set)

    del agg_ind3, agg_ind4
    gc.collect()

    # --- 4. Tab_vendas.xlsx (Streaming) ---
    agg_ind5 = {}
    agg_ind7 = {}
    agg_vendas_9 = {}
    vendas_por_chave_data = {}

    anos_set = set()
    meses_set = set()
    grupos_set = set()
    generos_set = set()
    negocios_set = set()
    produtos_ind7_set = set()

    rows_v = iter_excel_rows(path_vendas)
    headers_v = next(rows_v, None)
    if headers_v:
        idx_pv_v = _find_header_idx(headers_v, ["Ponto Venda Cód", "Ponto Venda Cod"])
        idx_cnpj_v = _find_header_idx(headers_v, ["Cnpj", "CNPJ"])
        idx_pcor_v = _find_header_idx(headers_v, ["Produto/Cor", "Produto/cor"])
        idx_grp_v = _find_header_idx(headers_v, ["Grupo"])
        idx_gen_v = _find_header_idx(headers_v, ["Gênero", "Genero"])
        idx_neg_v = _find_header_idx(headers_v, ["Negócio", "Negocio"])
        idx_desc_v = _find_header_idx(headers_v, ["Produto"])
        idx_ano_v = _find_header_idx(headers_v, ["Ano"])
        idx_mes_v = _find_header_idx(headers_v, ["Mês", "Mes"])
        idx_pecas_v = _find_header_idx(headers_v, ["Peças – Líquido", "Peças - Líquido", "Pecas - Liquido"])
        idx_valor_v = _find_header_idx(headers_v, ["Venda – Valor Líquido", "Venda - Valor Líquido", "Venda - Valor Liquido"])

        for row in rows_v:
            lj = map_loja_from_cnpj_or_pv(_cell(row, idx_cnpj_v), _cell(row, idx_pv_v))
            if not lj:
                continue

            pcor_raw = _cell(row, idx_pcor_v)
            pcor_clean = str(pcor_raw).strip() if pcor_raw is not None else ""
            prod_cod = pcor_clean[:4]

            desc_raw = _cell(row, idx_desc_v)
            desc = str(desc_raw).strip() if (desc_raw is not None and str(desc_raw).strip()) else "Sem Descrição"

            grp_raw = _cell(row, idx_grp_v)
            grp = str(grp_raw).strip() if (grp_raw is not None and str(grp_raw).strip()) else "Sem Grupo"

            gen_raw = _cell(row, idx_gen_v)
            gen = str(gen_raw).strip() if (gen_raw is not None and str(gen_raw).strip()) else "Sem Gênero"

            neg_raw = _cell(row, idx_neg_v)
            neg = str(neg_raw).strip() if (neg_raw is not None and str(neg_raw).strip()) else "Sem Negócio"

            ano_str = _clean_int_or_str(_cell(row, idx_ano_v))
            mes_str = _clean_int_or_str(_cell(row, idx_mes_v))
            ano_num = _parse_ano_int(ano_str)
            mes_num = _parse_mes_num(mes_str)

            pecas_liq = _to_float(_cell(row, idx_pecas_v), 0.0)
            valor_liq = _to_float(_cell(row, idx_valor_v), 0.0)

            if ano_str:
                anos_set.add(ano_str)
            if mes_str:
                meses_set.add(mes_str)
            grupos_set.add(grp)
            generos_set.add(gen)
            negocios_set.add(neg)
            if prod_cod:
                produtos_ind7_set.add(prod_cod)

            k5 = (lj, ano_str, mes_str, grp, gen, neg, prod_cod, desc)
            if k5 not in agg_ind5:
                agg_ind5[k5] = [0.0, 0.0]
            agg_ind5[k5][0] += pecas_liq
            agg_ind5[k5][1] += valor_liq

            k7 = (lj, prod_cod, neg, grp, gen, ano_num, ano_str, mes_num, mes_str)
            if k7 not in agg_ind7:
                agg_ind7[k7] = [0.0, 0.0]
            agg_ind7[k7][0] += pecas_liq
            agg_ind7[k7][1] += valor_liq

            if ano_num is not None and mes_num is not None and pcor_clean:
                k9v = (_norm_str(lj), _norm_str(pcor_clean), date(int(ano_num), int(mes_num), 1))
                agg_vendas_9[k9v] = agg_vendas_9.get(k9v, 0.0) + pecas_liq

    for (lj_n, pcor_n, dt_ref_m), qtd in agg_vendas_9.items():
        vendas_por_chave_data.setdefault((lj_n, pcor_n), []).append((dt_ref_m, qtd))

    ind5 = [
        {
            "Loja": lj, "Ano": ano, "Mes": mes, "Grupo": grp, "Genero": gen,
            "Negocio": neg, "Produto_cod": pcod, "Descricao_produto": desc,
            "Pecas_liq": vals[0], "Valor_liq": vals[1],
        }
        for (lj, ano, mes, grp, gen, neg, pcod, desc), vals in agg_ind5.items()
    ]
    ind7_base = [
        {
            "Loja": lj, "Produto_cod": pcod, "Negocio": neg, "Grupo": grp, "Genero": gen,
            "Ano_num": a_num, "Ano": a_str, "Mes_num": m_num, "Mes": m_str,
            "Pecas_liq": vals[0], "Valor_liq": vals[1],
        }
        for (lj, pcod, neg, grp, gen, a_num, a_str, m_num, m_str), vals in agg_ind7.items()
    ]

    anos_v = sorted(anos_set, key=lambda x: (0, int(x)) if x.isdigit() else (1, x), reverse=True)
    meses_v = sorted(meses_set, key=lambda x: (0, _parse_mes_num(x) or 99, x))
    grupos_v = sorted(grupos_set)
    generos_v = sorted(generos_set)
    negocios_v = sorted(negocios_set)
    produtos_ind7 = sorted(produtos_ind7_set)

    del agg_ind5, agg_ind7, agg_vendas_9
    gc.collect()

    # --- 5. Escuta_de_campo_produtos.xlsx (Indicador 9) ---
    ind9_records = []
    rows_esc = iter_excel_rows(path_escuta)
    headers_esc = next(rows_esc, None)
    if headers_esc:
        idx_loja_9 = _find_header_idx(headers_esc, ["Loja"])
        idx_data_9 = _find_header_idx(headers_esc, ["Data"])
        idx_art_9 = _find_header_idx(headers_esc, ["Artigo/cor", "Artigo/Cor", "Artigo"])
        idx_pq_9 = _find_header_idx(headers_esc, [
            "Porque não vendeu", "Porque nao vendeu",
            "Porque não vende", "Porque nao vende", "Por que não vende",
            "Descricao: porque nao vende", "Descrição: porque não vende",
        ])
        idx_infos_9 = _find_header_idx(headers_esc, [
            "Dados adicionais", "Dados adicionais (coluna Infos)", "Infos",
        ])
        idx_p_orig_9 = _find_header_idx(headers_esc, ["Preço original", "Preco original"])
        idx_p_rem_9 = _find_header_idx(headers_esc, ["Preço remarcado", "Preco remarcado"])
        idx_acao_9 = _find_header_idx(headers_esc, [
            "Sugestão de plano de ação da IA", "Sugestao de plano de acao da IA",
            "Sugestão de plano de ação", "Sugestao de plano de acao",
            "Plano de ação", "Plano de acao",
        ])

        for row in rows_esc:
            loja_9 = resolver_loja_oficial(_cell(row, idx_loja_9)) if idx_loja_9 is not None else ""
            if not loja_9 or loja_9 not in LOJAS_ORDEM:
                continue

            art_raw = _cell(row, idx_art_9)
            artigo_9 = str(art_raw).strip() if art_raw is not None else ""
            if not artigo_9:
                continue

            dt_val = _cell(row, idx_data_9)
            dt_escuta_9 = _parse_date_obj(dt_val)
            data_9 = _format_data_br(dt_val)

            pq_raw = _cell(row, idx_pq_9)
            porque_9 = (
                str(pq_raw).strip()
                if (pq_raw is not None and str(pq_raw).strip())
                else "Sem resposta registrada na pesquisa"
            )

            inf_raw = _cell(row, idx_infos_9)
            infos_9 = (
                str(inf_raw).strip()
                if (inf_raw is not None and str(inf_raw).strip())
                else "-"
            )

            p_orig_9 = _parse_float_or_none(_cell(row, idx_p_orig_9))
            p_rem_9 = _parse_float_or_none(_cell(row, idx_p_rem_9))

            acao_raw = _cell(row, idx_acao_9)
            if acao_raw is not None and str(acao_raw).strip():
                acao_9 = str(acao_raw).strip()
            else:
                pq_low = _norm_str(porque_9)
                if "estoque" in pq_low or "expost" in pq_low or "viu" in pq_low:
                    acao_9 = "Transferir do estoque para exposição visível na loja e alinhar oferta ativa com a equipe."
                elif "preco" in pq_low or "valor" in pq_low or "caro" in pq_low:
                    acao_9 = "Avaliar remarcação promocional e destacar o preço em área de saldos/ofertas."
                elif "cor" in pq_low or "estampa" in pq_low or "listra" in pq_low:
                    acao_9 = "Montar combinações com peças lisas/neutras e testar destaque visual no salão."
                else:
                    acao_9 = "Revisar exposição, caimento no provador e definir ação comercial para giro."

            est_atual_9 = float(estoque_total_map.get((_norm_str(loja_9), _norm_str(artigo_9)), 0.0))
            img_url_9 = get_product_image_url(artigo_9, BASE_DATA_DIR)

            vendas_depois_9 = 0.0
            if dt_escuta_9 is not None:
                for dt_mes_venda, qtd_pecas in vendas_por_chave_data.get((_norm_str(loja_9), _norm_str(artigo_9)), []):
                    if dt_mes_venda >= dt_escuta_9:
                        vendas_depois_9 += qtd_pecas

            vendas_depois_9 = round(vendas_depois_9, 2)
            est_atual_round = round(est_atual_9, 2)
            ainda_encalhado_9 = "Sim" if (est_atual_round > 0 and vendas_depois_9 == 0) else "Nao"

            ind9_records.append({
                "Imagem": img_url_9,
                "Loja": loja_9,
                "Data": data_9,
                "Artigo_cor": artigo_9,
                "Porque_nao_vende": porque_9,
                "Dados_adicionais": infos_9,
                "Preco_original": p_orig_9,
                "Preco_remarcado": p_rem_9,
                "Estoque_atual": est_atual_round,
                "Vendas_depois_escuta": vendas_depois_9,
                "Ainda_encalhado": ainda_encalhado_9,
                "Plano_acao": acao_9,
            })

    artigos_ind9 = sorted({x["Artigo_cor"] for x in ind9_records if x.get("Artigo_cor")})
    datas_ind9 = sorted(
        {x["Data"] for x in ind9_records if x.get("Data")},
        key=lambda s: (_parse_date_obj(s) or date.min),
        reverse=True,
    )

    del estoque_total_map, vendas_por_chave_data
    gc.collect()

    return {
        "ind1": ind1,
        "ind2": ind2,
        "ind3": ind3,
        "ind4": ind4,
        "ind5": ind5,
        "ind5_estoque": ind5_estoque,
        "ind5_pendente": ind5_pendente,
        "ind6": ind6,
        "ind7_base": ind7_base,
        "ind8": ind8,
        "ind9": ind9_records,
        "colecao_atual": colecao_atual_label,
        "dados_atualizados_ate": dados_ate_str,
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
            "artigos_ind9": ["Todos"] + artigos_ind9,
            "datas_ind9": ["Todos"] + datas_ind9,
            "ainda_encalhado_ind9": ["Sim", "Nao"],
        },
        "ref_date": dados_ate_str,
    }


def get_data_cache() -> dict:
    global _DATA_CACHE
    if _DATA_CACHE is None:
        _DATA_CACHE = build_datasets()
    return _DATA_CACHE


def _get_loja_permitida_sessao() -> str | None:
    loja_sess = session.get("loja_permitida")
    if loja_sess:
        return loja_sess
    return resolver_loja_usuario(session.get("usuario"))


def _get_filtros_para_usuario(loja_permitida: str | None) -> dict:
    filtros = dict(get_data_cache()["filtros"])
    if loja_permitida:
        filtros["lojas"] = [loja_permitida]
    else:
        filtros["lojas"] = ["Todas"] + LOJAS_ORDEM
    return filtros


def _get_multi_arg(param_name: str, default_all: str = "Todos") -> list[str]:
    vals = [v.strip() for v in request.args.getlist(param_name) if v and v.strip()]
    if not vals or default_all in vals:
        return []
    return vals


@app.route("/data-img/<path:filename>")
@login_required
def serve_data_image(filename: str):
    if not filename.lower().endswith(".png"):
        abort(404)
    return send_from_directory(BASE_DATA_DIR, filename)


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
    cache = get_data_cache()
    loja_permitida = _get_loja_permitida_sessao()
    dados_ate = cache.get("dados_atualizados_ate") or get_ref_date().strftime("%d/%m/%Y")
    return render_template(
        "dashboard.html",
        filtros=_get_filtros_para_usuario(loja_permitida),
        loja_permitida=loja_permitida or "",
        usuario_logado=session.get("usuario", ""),
        ref_date=dados_ate,
    )


@app.route("/api/dados")
@login_required
def api_dados():
    cache = get_data_cache()
    ref_date = get_ref_date()
    ref_chave_crono = get_ref_chave_crono(ref_date)

    loja_permitida = _get_loja_permitida_sessao()
    lojas_solicitadas = _get_multi_arg("loja", "Todas")
    lojas_filtro = [loja_permitida] if loja_permitida else lojas_solicitadas

    def _match_loja(val_loja: str) -> bool:
        return not lojas_filtro or val_loja in lojas_filtro

    # Suporta seleção única e múltipla em todos os filtros
    i3_cols_com = _get_multi_arg("i3_col_com", "Todas")
    i3_colecoes = _get_multi_arg("i3_colecao", "Todas")

    i4_cols_com = _get_multi_arg("i4_col_com", "Todas")
    i4_colecoes = _get_multi_arg("i4_colecao", "Todas")

    i5_anos = _get_multi_arg("i5_ano", "Todos")
    i5_meses = _get_multi_arg("i5_mes", "Todos")
    i5_grupos = _get_multi_arg("i5_grupo", "Todos")
    i5_generos = _get_multi_arg("i5_genero", "Todos")
    i5_negocios = _get_multi_arg("i5_negocio", "Todos")
    i5_metrica = request.args.get("i5_metrica", "pecas")

    i6_produtos = _get_multi_arg("i6_produto", "Todos")
    i6_atrasados = _get_multi_arg("i6_atrasado", "Todos")

    i7_produtos = _get_multi_arg("i7_produto", "Todos")
    i7_negocios = _get_multi_arg("i7_negocio", "Todos")
    i7_grupos = _get_multi_arg("i7_grupo", "Todos")
    i7_anos = _get_multi_arg("i7_ano", "Todos")
    i7_meses = _get_multi_arg("i7_mes", "Todos")
    i7_metrica = request.args.get("i7_metrica", "pecas")

    i8_produtos = _get_multi_arg("i8_produto", "Todos")
    i8_artigos = _get_multi_arg("i8_artigo", "Todos")

    i9_artigos = _get_multi_arg("i9_artigo", "Todos")
    i9_datas = _get_multi_arg("i9_data", "Todos")
    i9_encalhado = _get_multi_arg("i9_ainda_encalhado", "Todos")

    # Indicador 1
    agg1 = {}
    for x in cache["ind1"]:
        if _match_loja(x["Loja"]):
            agg1[x["Artigo"]] = agg1.get(x["Artigo"], 0.0) + x["Pecas_Atrasadas"]
    res1 = [
        {"Artigo": k, "Pecas_Atrasadas": round(v, 2)}
        for k, v in sorted(agg1.items(), key=lambda item: item[0])
        if v > 0
    ]

    # Indicador 2
    agg2 = {}
    for x in cache["ind2"]:
        if _match_loja(x["Loja"]) and x["Chave_Crono"] < ref_chave_crono:
            chave_item = (x["Chave_Crono"], x["Embarque_MMYYQ"])
            agg2[chave_item] = agg2.get(chave_item, 0.0) + x["Pecas_Atrasadas"]
    res2 = [
        {"Embarque": k[1], "Pecas_Atrasadas": round(v, 2)}
        for k, v in sorted(agg2.items(), key=lambda item: item[0][0])
        if v > 0
    ]

    # Indicador 3
    agg3 = {}
    for x in cache["ind3"]:
        if (
            _match_loja(x["Loja"])
            and (not i3_cols_com or x["Col_com"] in i3_cols_com)
            and (not i3_colecoes or x["Colecao"] in i3_colecoes)
        ):
            agg3[x["Grupo"]] = agg3.get(x["Grupo"], 0.0) + x["Estoque_Sem_Venda_45d"]
    res3 = [
        {"Grupo": k, "Estoque": round(v, 2)}
        for k, v in sorted(agg3.items(), key=lambda item: item[1], reverse=True)
        if v > 0
    ]

    # Indicador 4
    agg4 = {}
    for x in cache["ind4"]:
        if (
            _match_loja(x["Loja"])
            and (not i4_cols_com or x["Col_com"] in i4_cols_com)
            and (not i4_colecoes or x["Colecao"] in i4_colecoes)
        ):
            agg4[x["Piramide"]] = agg4.get(x["Piramide"], 0.0) + x["Estoque_Sem_Venda"]
    res4 = [
        {"Piramide": k, "Estoque": round(v, 2)}
        for k, v in sorted(agg4.items(), key=lambda item: item[1], reverse=True)
        if v > 0
    ]

    # Indicador 5
    agg5 = {}
    campo_v = "Pecas_liq" if i5_metrica == "pecas" else "Valor_liq"
    for x in cache["ind5"]:
        if (
            _match_loja(x["Loja"])
            and (not i5_anos or x["Ano"] in i5_anos)
            and (not i5_meses or x["Mes"] in i5_meses)
            and (not i5_grupos or x["Grupo"] in i5_grupos)
            and (not i5_generos or x["Genero"] in i5_generos)
            and (not i5_negocios or x["Negocio"] in i5_negocios)
        ):
            chave = (x["Produto_cod"], x["Descricao_produto"])
            agg5[chave] = agg5.get(chave, 0.0) + x[campo_v]

    est_por_prod = {}
    for x in cache["ind5_estoque"]:
        if _match_loja(x["Loja"]):
            prod = x["Produto"]
            if prod not in est_por_prod:
                est_por_prod[prod] = {"fisico": 0.0, "transito": 0.0}
            est_por_prod[prod]["fisico"] += x["Estoque_Fisico"]
            est_por_prod[prod]["transito"] += x["Estoque_Transito"]

    pend_por_prod = {}
    for x in cache["ind5_pendente"]:
        if _match_loja(x["Loja"]):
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

    # Indicador 6 (mesma regra de quinzena dos indicadores 1 e 2; agrupado por mês/ano sem quinzena)
    agg6 = {}
    for x in cache["ind6"]:
        if _match_loja(x["Loja"]) and (not i6_produtos or x["Produto"] in i6_produtos):
            is_atrasado = bool(x.get("Atrasado", False))
            rotulo_atrasado = "Sim" if is_atrasado else "Não"
            if i6_atrasados and rotulo_atrasado not in i6_atrasados:
                continue
            chave = (x["Produto"], x["Item"], x["Embarque_MMYY"], int(x["Chave_Mes"]), is_atrasado)
            agg6[chave] = agg6.get(chave, 0.0) + x["Pecas_Aguardando"]

    res6 = []
    for (prod, item_nome, emb, _c_mes, is_atrasado), val in sorted(
        agg6.items(), key=lambda item: (item[0][2], -item[1])
    ):
        if val <= 0:
            continue
        res6.append({
            "Produto": prod,
            "Item": item_nome,
            "Embarque": emb,
            "Pecas_Aguardando": round(val, 2),
            "Atrasado": is_atrasado,
        })

    # Indicador 7
    prods_7_set = {p[:4].upper() for p in i7_produtos if p}
    meses_alvo_set = {m for m in (_parse_mes_num(m_str) for m_str in i7_meses) if m is not None}
    anos_alvo_set = {a for a in (_parse_ano_int(a_str) for a_str in i7_anos) if a is not None}

    r7_base = [
        x for x in cache["ind7_base"]
        if _match_loja(x["Loja"])
        and (not prods_7_set or x["Produto_cod"].upper() in prods_7_set)
        and (not i7_negocios or x["Negocio"] in i7_negocios)
        and (not i7_grupos or x["Grupo"] in i7_grupos)
        and x["Ano_num"] is not None
        and (not meses_alvo_set or x["Mes_num"] in meses_alvo_set)
    ]

    anos_disponiveis = sorted({x["Ano_num"] for x in r7_base if x["Ano_num"] is not None})
    if anos_alvo_set:
        anos_atual = anos_alvo_set
        anos_sss = {a - 1 for a in anos_alvo_set}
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

    # Indicador 8
    agg8 = {}
    for x in cache["ind8"]:
        if (
            _match_loja(x["Loja"])
            and (not i8_produtos or x["Produto"] in i8_produtos)
            and (not i8_artigos or x["Artigo"] in i8_artigos)
        ):
            agg8[x["Motivo"]] = agg8.get(x["Motivo"], 0.0) + x["Pecas_Canceladas"]
    res8 = [
        {"Motivo": k, "Pecas_Canceladas": round(v, 2)}
        for k, v in sorted(agg8.items(), key=lambda item: item[1], reverse=True)
        if v > 0
    ]

    # Indicador 9
    artigos_9_norm = {_norm_str(a) for a in i9_artigos}
    datas_9_norm = {_format_data_br(d) for d in i9_datas}
    encalhado_9_norm = {_norm_str(e) for e in i9_encalhado}

    res9 = [
        x for x in cache["ind9"]
        if _match_loja(x["Loja"])
        and (not artigos_9_norm or _norm_str(x["Artigo_cor"]) in artigos_9_norm)
        and (not datas_9_norm or _format_data_br(x["Data"]) in datas_9_norm)
        and (not encalhado_9_norm or _norm_str(x["Ainda_encalhado"]) in encalhado_9_norm)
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
        "ind9": len(res9),
        "ind9_estoque": round(sum(float(item.get("Estoque_atual") or 0.0) for item in res9), 2),
        "ind9_vendas_depois": round(sum(float(item.get("Vendas_depois_escuta") or 0.0) for item in res9), 2),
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
        "ind9": res9,
        "colecao_atual": cache.get("colecao_atual", ""),
        "dados_atualizados_ate": cache.get("dados_atualizados_ate", ref_date.strftime("%d/%m/%Y")),
        "totais": totais,
    })


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)