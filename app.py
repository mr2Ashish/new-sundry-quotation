import io
import json
import os
import re
import tempfile
import math
from datetime import date, datetime
from difflib import SequenceMatcher
from urllib.parse import quote

import openpyxl
import pandas as pd
import pdfplumber
import streamlit as st
from docx import Document
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Optional dependencies (graceful fallback)
try:
    from PIL import Image as PILImage
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    import fpdf
    from fpdf import FPDF
    HAS_FPDF = True
    IS_FPDF2 = int(str(getattr(fpdf, "__version__", "1")).split(".")[0]) >= 2
except ImportError:
    HAS_FPDF = False
    IS_FPDF2 = False

try:
    import gspread
    from google.oauth2.service_account import Credentials
    HAS_GSPREAD = True
except ImportError:
    HAS_GSPREAD = False

try:
    import qrcode
    HAS_QRCODE = True
except ImportError:
    HAS_QRCODE = False


# ============================================================
# PAGE CONFIG, CONSTANTS & CSS
# ============================================================
st.set_page_config(
    page_title="SundryQuote Pro — Enterprise BOM Quotation System",
    page_icon="📊",
    layout="wide",
)

DB_FILE = "mastersheet_db.csv"
INITIAL_SEED_FILE = "final_table_checked.csv"
ALIAS_FILE = "alias_memory.csv"
HISTORY_FILE = "quotation_history.json"
CLOUD_CFG_FILE = "gsheet_config.json"
LOGO_FILE = "company_logo.png"
STOCK_FILE = "store_stock_db.csv"
STOCK_COLS = ["main_material", "sub_material", "available_qty", "bin_location", "last_updated"]
AUDIT_LOG_FILE = "audit_log.csv"
AUDIT_LOG_COLS = ["timestamp", "user", "module", "action", "item_or_ref", "old_value", "new_value", "details"]

MASTER_COLS = ["main_material", "sub_material", "purchase_price", "discount", "pack_size", "last_updated"]
ALIAS_COLS = ["bom_strict_key", "bom_sample_name", "master_strict_key", "master_sub_material", "created_at"]

DEFAULT_TERMS = """1. Prices: Ex-Works, exclusive of GST and P&F unless specified above.
2. Delivery: 2-3 weeks from receipt of technically & commercially clear PO.
3. Payment Terms: 100% against proforma invoice prior to dispatch / 30 days credit as agreed.
4. Validity: This quotation is valid for 30 days from the date of issue.
5. Make: Standard reputed industrial make unless specifically stated."""

st.markdown(
    """
    <style>
    .main-header {
        background: linear-gradient(90deg, #1F4E78 0%, #2B6CB0 100%);
        padding: 1.15rem 1.5rem;
        border-radius: 10px;
        color: white;
        margin-bottom: 1.1rem;
    }
    .main-header h1 { margin: 0; font-size: 1.75rem; color: white; }
    .main-header p { margin: 0.25rem 0 0 0; opacity: 0.92; font-size: 0.93rem; }

    /* Wrap long sub-material names inside Streamlit selectbox menus */
    div[data-baseweb="popover"] ul[role="listbox"] li {
        white-space: normal !important;
        word-wrap: break-word !important;
        height: auto !important;
        min-height: 38px !important;
        line-height: 1.35 !important;
        padding-top: 8px !important;
        padding-bottom: 8px !important;
        border-bottom: 1px solid #EDF2F7 !important;
    }
    div[data-baseweb="select"] > div {
        min-height: 42px !important;
        height: auto !important;
    }
    div[data-baseweb="select"] span {
        white-space: normal !important;
        word-break: break-word !important;
    }

    /* Color-coded Review Item Cards: YES (Green) vs NO (Red) */
    .bom-card-yes {
        background-color: #ECFDF5;
        border: 2px solid #10B981;
        border-left: 8px solid #059669;
        padding: 10px 14px;
        border-radius: 8px;
        margin-bottom: 8px;
    }
    .bom-card-no {
        background-color: #FEF2F2;
        border: 2px solid #F87171;
        border-left: 8px solid #DC2626;
        padding: 10px 14px;
        border-radius: 8px;
        margin-bottom: 8px;
    }
    .pill-yes {
        background-color: #059669;
        color: #FFFFFF;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 700;
        letter-spacing: 0.4px;
        display: inline-block;
        margin-bottom: 5px;
    }
    .pill-no {
        background-color: #DC2626;
        color: #FFFFFF;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 700;
        letter-spacing: 0.4px;
        display: inline-block;
        margin-bottom: 5px;
    }
    .bom-title-text {
        font-size: 0.96rem;
        font-weight: 700;
        color: #1A202C;
        word-break: break-word;
        margin: 2px 0 4px 0;
    }
    .bom-meta-text {
        font-size: 0.83rem;
        color: #4A5568;
    }
    .master-name-box-yes {
        background-color: #D1FAE5;
        border-left: 4px solid #059669;
        padding: 8px 12px;
        border-radius: 4px;
        font-size: 0.91rem;
        color: #064E3B;
        margin-top: 6px;
        margin-bottom: 6px;
        word-break: break-word;
    }
    .master-name-box-no {
        background-color: #F8FAFC;
        border-left: 4px solid #94A3B8;
        padding: 8px 12px;
        border-radius: 4px;
        font-size: 0.91rem;
        color: #334155;
        margin-top: 6px;
        margin-bottom: 6px;
        word-break: break-word;
    }
    .warn-badge {
        background-color: #FFF5F5;
        border: 1px solid #FEB2B2;
        color: #C53030;
        padding: 4px 10px;
        border-radius: 5px;
        font-size: 0.84rem;
        font-weight: 600;
        display: inline-block;
        margin-top: 4px;
    }
    .safe-badge {
        background-color: #F0FFF4;
        border: 1px solid #9AE6B4;
        color: #22543D;
        padding: 4px 10px;
        border-radius: 5px;
        font-size: 0.84rem;
        font-weight: 600;
        display: inline-block;
        margin-top: 4px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# COMPANY LOGO UTILITIES
# ============================================================
def normalize_logo_png(raw_bytes: bytes, max_w: int = 380, max_h: int = 120) -> bytes:
    if not HAS_PIL:
        return raw_bytes
    im = PILImage.open(io.BytesIO(raw_bytes))
    if im.mode not in ("RGB", "RGBA"):
        im = im.convert("RGBA")
    im.thumbnail((max_w, max_h), PILImage.LANCZOS)
    out = io.BytesIO()
    im.save(out, format="PNG")
    return out.getvalue()


def save_logo_bytes(raw_bytes: bytes) -> bytes:
    norm = normalize_logo_png(raw_bytes)
    try:
        with open(LOGO_FILE, "wb") as f:
            f.write(norm)
    except Exception:
        pass
    st.session_state["company_logo_bytes"] = norm
    return norm


def load_logo_bytes():
    if st.session_state.get("company_logo_bytes"):
        return st.session_state["company_logo_bytes"]
    if os.path.exists(LOGO_FILE):
        try:
            with open(LOGO_FILE, "rb") as f:
                data = f.read()
            st.session_state["company_logo_bytes"] = data
            return data
        except Exception:
            return None
    return None


def clear_logo():
    st.session_state["company_logo_bytes"] = None
    if os.path.exists(LOGO_FILE):
        try:
            os.remove(LOGO_FILE)
        except Exception:
            pass


# ============================================================
# STRICT KEY & MATCHING UTILITIES
# ============================================================
def strict_alnum_key(text: str) -> str:
    """Ignores spaces, commas, punctuation, symbols, and case. Keeps all A-Z and 0-9 strictly."""
    return re.sub(r"[^A-Za-z0-9]", "", str(text).upper())


def extract_tokens(text: str) -> set:
    return set(re.findall(r"[A-Z0-9]+", str(text).upper()))


def extract_numbers(text: str) -> set:
    return set(re.findall(r"\d+(?:\.\d+)?", str(text)))


def get_top_close_matches(bom_sub: str, bom_main: str, master_df: pd.DataFrame, top_n: int = 5):
    bom_key = strict_alnum_key(bom_sub)
    bom_tokens = extract_tokens(bom_sub)
    bom_nums = extract_numbers(bom_sub)
    bom_main_tokens = extract_tokens(bom_main)

    scored = []
    for idx, row in master_df.iterrows():
        m_sub = row["sub_material"]
        m_main = row["main_material"]
        m_key = strict_alnum_key(m_sub)
        m_tokens = extract_tokens(m_sub)
        m_nums = extract_numbers(m_sub)
        m_main_tokens = extract_tokens(m_main)

        seq_score = SequenceMatcher(None, bom_key, m_key).ratio()
        tok_union = len(bom_tokens | m_tokens)
        tok_score = (len(bom_tokens & m_tokens) / tok_union) if tok_union else 0.0

        num_mismatch = False
        if bom_nums and m_nums:
            num_score = len(bom_nums & m_nums) / max(len(bom_nums), len(m_nums))
            if bom_nums != m_nums:
                num_mismatch = True
        elif not bom_nums and not m_nums:
            num_score = 1.0
        else:
            num_score = 0.0
            num_mismatch = True

        main_bonus = 0.06 if (bom_main_tokens & m_main_tokens) else 0.0
        mismatch_penalty = 0.15 if num_mismatch else 0.0
        raw_score = (0.45 * seq_score) + (0.25 * tok_score) + (0.30 * num_score) + main_bonus - mismatch_penalty
        final_score = max(0.0, min(0.99, raw_score))

        scored.append(
            {
                "master_idx": idx,
                "main_material": m_main,
                "sub_material": m_sub,
                "purchase_price": float(row["purchase_price"]),
                "discount": float(row["discount"]),
                "score": round(final_score * 100, 1),
                "num_mismatch": num_mismatch,
                "bom_only_nums": sorted(bom_nums - m_nums),
                "master_only_nums": sorted(m_nums - bom_nums),
            }
        )

    scored.sort(key=lambda x: x["score"], reverse=True)
    return scored[:top_n]


# ============================================================
# LOCAL + GOOGLE SHEETS CLOUD STORAGE & TOML GENERATOR
# ============================================================
def generate_streamlit_toml(gsheet_url: str, sa_dict: dict) -> str:
    lines = [f"gsheet_url = {json.dumps(str(gsheet_url).strip())}", "", "[gcp_service_account]"]
    for k, v in sa_dict.items():
        lines.append(f"{k} = {json.dumps(v)}")
    return "\n".join(lines)


def load_cloud_config() -> dict:
    try:
        if "gcp_service_account" in st.secrets and "gsheet_url" in st.secrets:
            return {
                "enabled": True,
                "auto_sync": True,
                "gsheet_url": st.secrets["gsheet_url"],
                "service_account": dict(st.secrets["gcp_service_account"]),
                "source": "streamlit_secrets",
            }
    except Exception:
        pass

    if os.path.exists(CLOUD_CFG_FILE):
        try:
            with open(CLOUD_CFG_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
                cfg["source"] = "local_config"
                return cfg
        except Exception:
            pass
    return {"enabled": False, "auto_sync": False, "gsheet_url": "", "service_account": None, "source": "none"}


def save_cloud_config(cfg: dict) -> None:
    to_save = {
        "enabled": bool(cfg.get("enabled", False)),
        "auto_sync": bool(cfg.get("auto_sync", False)),
        "gsheet_url": str(cfg.get("gsheet_url", "")).strip(),
        "service_account": cfg.get("service_account"),
    }
    with open(CLOUD_CFG_FILE, "w", encoding="utf-8") as f:
        json.dump(to_save, f, indent=2)


def get_gsheet_spreadsheet(cfg: dict):
    if not HAS_GSPREAD:
        raise RuntimeError("Missing libraries. Run: pip install gspread google-auth")
    if not cfg.get("service_account") or not cfg.get("gsheet_url"):
        raise RuntimeError("Google Sheet URL or Service Account JSON is not configured.")
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(cfg["service_account"], scopes=scopes)
    client = gspread.authorize(creds)
    return client.open_by_url(cfg["gsheet_url"])


def get_or_create_worksheet(sh, title: str, headers: list):
    try:
        ws = sh.worksheet(title)
    except Exception:
        ws = sh.add_worksheet(title=title, rows=500, cols=max(10, len(headers)))
        ws.update(values=[headers], range_name="A1")
    return ws


def push_df_to_gsheet(df: pd.DataFrame, tab_name: str, cfg: dict):
    sh = get_gsheet_spreadsheet(cfg)
    ws = get_or_create_worksheet(sh, tab_name, list(df.columns))
    ws.clear()
    rows = [list(df.columns)] + df.fillna("").astype(str).values.tolist()
    ws.update(values=rows, range_name="A1")


def pull_df_from_gsheet(tab_name: str, expected_cols: list, cfg: dict) -> pd.DataFrame:
    sh = get_gsheet_spreadsheet(cfg)
    ws = get_or_create_worksheet(sh, tab_name, expected_cols)
    records = ws.get_all_records()
    if not records:
        return pd.DataFrame(columns=expected_cols)
    return pd.DataFrame(records)


def push_history_to_gsheet(history: list, cfg: dict):
    rows = []
    for h in history:
        rows.append(
            {
                "id": h.get("id", ""),
                "annexure_no": h.get("annexure_no", ""),
                "revision": h.get("revision", 0),
                "created_at": h.get("created_at", ""),
                "customer": h.get("customer", ""),
                "project": h.get("project", ""),
                "grand_total": h.get("grand_total", 0.0),
                "payload_json": json.dumps(h, ensure_ascii=False),
            }
        )
    cols = ["id", "annexure_no", "revision", "created_at", "customer", "project", "grand_total", "payload_json"]
    df_h = pd.DataFrame(rows, columns=cols)
    push_df_to_gsheet(df_h, "Quotation_History", cfg)


def pull_history_from_gsheet(cfg: dict) -> list:
    cols = ["id", "annexure_no", "revision", "created_at", "customer", "project", "grand_total", "payload_json"]
    df_h = pull_df_from_gsheet("Quotation_History", cols, cfg)
    history = []
    for _, r in df_h.iterrows():
        raw = str(r.get("payload_json", "")).strip()
        if raw:
            try:
                history.append(json.loads(raw))
            except Exception:
                continue
    return history


def bootstrap_from_cloud_once():
    if st.session_state.get("_cloud_bootstrapped"):
        return
    cfg = load_cloud_config()
    if cfg.get("source") == "streamlit_secrets" and HAS_GSPREAD:
        try:
            m_cloud = pull_df_from_gsheet("Mastersheet", MASTER_COLS, cfg)
            if not m_cloud.empty:
                save_mastersheet(m_cloud, sync_cloud=False)
            a_cloud = pull_df_from_gsheet("Alias_Memory", ALIAS_COLS, cfg)
            if not a_cloud.empty:
                save_aliases(a_cloud, sync_cloud=False)
            h_cloud = pull_history_from_gsheet(cfg)
            if h_cloud:
                save_history(h_cloud, sync_cloud=False)
            s_cloud = pull_df_from_gsheet("Store_Stock", STOCK_COLS, cfg)
            if not s_cloud.empty:
                save_store_stock(s_cloud, sync_cloud=False)
            al_cloud = pull_df_from_gsheet("Audit_Log", AUDIT_LOG_COLS, cfg)
            if not al_cloud.empty:
                al_cloud[AUDIT_LOG_COLS].iloc[::-1].to_csv(AUDIT_LOG_FILE, index=False, encoding="utf-8-sig")
        except Exception:
            pass
    st.session_state["_cloud_bootstrapped"] = True


# ============================================================
# 🕵️ IMMUTABLE CHANGE & PRICE AUDIT LOG ENGINE
# ============================================================
def get_current_actor() -> str:
    if st.session_state.get("is_manager"):
        return st.session_state.get("approver_name") or "Manager"
    return "Sales / Estimation User"


def load_audit_log() -> pd.DataFrame:
    if os.path.exists(AUDIT_LOG_FILE):
        try:
            df = pd.read_csv(AUDIT_LOG_FILE, encoding="utf-8-sig")
            for c in AUDIT_LOG_COLS:
                if c not in df.columns:
                    df[c] = ""
            return df[AUDIT_LOG_COLS].fillna("").astype(str)
        except Exception:
            pass
    return pd.DataFrame(columns=AUDIT_LOG_COLS)


def append_audit_log(entries: list, sync_cloud: bool = True) -> None:
    """Append-only audit logger. Never overwrites or deletes historical rows."""
    if not entries:
        return
    clean_rows = [{c: str(e.get(c, "")) for c in AUDIT_LOG_COLS} for e in entries]
    new_df = pd.DataFrame(clean_rows, columns=AUDIT_LOG_COLS)
    existing = load_audit_log()
    pd.concat([new_df, existing], ignore_index=True).to_csv(AUDIT_LOG_FILE, index=False, encoding="utf-8-sig")

    if sync_cloud:
        cfg = load_cloud_config()
        if cfg.get("enabled") and cfg.get("auto_sync") and HAS_GSPREAD:
            try:
                sh = get_gsheet_spreadsheet(cfg)
                ws = get_or_create_worksheet(sh, "Audit_Log", AUDIT_LOG_COLS)
                rows_to_append = [[r[c] for c in AUDIT_LOG_COLS] for r in clean_rows]
                ws.append_rows(rows_to_append, value_input_option="USER_ENTERED")
            except Exception as e:
                st.toast(f"Cloud sync warning (Audit_Log): {e}", icon="⚠️")


def log_audit_event(module: str, action: str, item_or_ref: str, old_value: str = "-", new_value: str = "-", details: str = "") -> None:
    append_audit_log(
        [
            {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "user": get_current_actor(),
                "module": module,
                "action": action,
                "item_or_ref": item_or_ref,
                "old_value": old_value,
                "new_value": new_value,
                "details": details,
            }
        ]
    )


def diff_mastersheet_for_audit(old_df: pd.DataFrame, new_df: pd.DataFrame, reason: str = "Mastersheet Save") -> list:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    actor = get_current_actor()

    def _to_map(df):
        out = {}
        if df is not None and not df.empty:
            for _, r in df.iterrows():
                out[strict_alnum_key(r["sub_material"])] = {
                    "main": str(r.get("main_material", "")),
                    "sub": str(r.get("sub_material", "")),
                    "price": float(r.get("purchase_price", 0.0)),
                    "disc": float(r.get("discount", 0.0)),
                    "pack": float(r.get("pack_size", 1.0)),
                }
        return out

    old_map, new_map = _to_map(old_df), _to_map(new_df)
    entries = []

    for k, nv in new_map.items():
        if k not in old_map:
            entries.append({
                "timestamp": now_str, "user": actor, "module": "Mastersheet", "action": "ADDED",
                "item_or_ref": nv["sub"], "old_value": "-",
                "new_value": f"Rate={nv['price']:,.2f} | Disc={nv['disc']:g}% | MOQ={nv['pack']:g}",
                "details": f"{reason} (Group: {nv['main']})",
            })
        else:
            ov = old_map[k]
            c_old, c_new = [], []
            if abs(nv["price"] - ov["price"]) > 1e-6:
                c_old.append(f"Rate={ov['price']:,.2f}"); c_new.append(f"Rate={nv['price']:,.2f}")
            if abs(nv["disc"] - ov["disc"]) > 1e-6:
                c_old.append(f"Disc={ov['disc']:g}%"); c_new.append(f"Disc={nv['disc']:g}%")
            if abs(nv["pack"] - ov["pack"]) > 1e-6:
                c_old.append(f"MOQ={ov['pack']:g}"); c_new.append(f"MOQ={nv['pack']:g}")
            if c_old:
                entries.append({
                    "timestamp": now_str, "user": actor, "module": "Mastersheet", "action": "PRICE_UPDATED",
                    "item_or_ref": nv["sub"], "old_value": " | ".join(c_old),
                    "new_value": " | ".join(c_new), "details": reason,
                })

    for k, ov in old_map.items():
        if k not in new_map:
            entries.append({
                "timestamp": now_str, "user": actor, "module": "Mastersheet", "action": "DELETED",
                "item_or_ref": ov["sub"], "old_value": f"Rate={ov['price']:,.2f} | Disc={ov['disc']:g}%",
                "new_value": "REMOVED", "details": reason,
            })
    return entries


# ============================================================
# MASTERSHEET, ALIAS MEMORY & QUOTATION HISTORY PERSISTENCE
# ============================================================
def clean_master_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    rename_map = {}
    for col in df.columns:
        c = str(col).strip().lower().replace(" ", "_")
        if "main" in c:
            rename_map[col] = "main_material"
        elif "sub" in c or "desc" in c or "item" in c:
            rename_map[col] = "sub_material"
        elif "purchase" in c or "price" in c or "rate" in c:
            rename_map[col] = "purchase_price"
        elif "disc" in c:
            rename_map[col] = "discount"
        elif "pack" in c or "moq" in c:
            rename_map[col] = "pack_size"
        elif "updated" in c or "date" in c:
            rename_map[col] = "last_updated"
    df = df.rename(columns=rename_map)

    for col in MASTER_COLS:
        if col not in df.columns:
            if col in ("main_material", "sub_material", "last_updated"):
                df[col] = ""
            elif col == "pack_size":
                df[col] = 1.0
            else:
                df[col] = 0.0

    df = df[MASTER_COLS]
    df["main_material"] = df["main_material"].fillna("").astype(str).str.strip()
    df["sub_material"] = df["sub_material"].fillna("").astype(str).str.strip()
    df["purchase_price"] = pd.to_numeric(df["purchase_price"], errors="coerce").fillna(0.0)
    df["discount"] = pd.to_numeric(df["discount"], errors="coerce").fillna(0.0)
    df["pack_size"] = pd.to_numeric(df["pack_size"], errors="coerce").fillna(1.0).clip(lower=1.0)
    df["last_updated"] = df["last_updated"].fillna("").astype(str).str.strip()
    return df[df["sub_material"] != ""].reset_index(drop=True)


def load_mastersheet() -> pd.DataFrame:
    if os.path.exists(DB_FILE):
        return clean_master_df(pd.read_csv(DB_FILE, encoding="utf-8-sig"))
    if os.path.exists(INITIAL_SEED_FILE):
        df = clean_master_df(pd.read_csv(INITIAL_SEED_FILE, encoding="utf-8-sig"))
        save_mastersheet(df, sync_cloud=False, auto_stamp=False)
        return df
    today_str = date.today().strftime("%Y-%m-%d")
    starter = pd.DataFrame(
        [
            {"main_material": "CABLE TIE", "sub_material": "CABLE TIE 100MM (100 TIES /PACK)", "purchase_price": 52.0, "discount": 50.0, "pack_size": 1.0, "last_updated": today_str},
            {"main_material": "CABLE TIE", "sub_material": "CABLE TIE 200MM (100 TIES /PACK)", "purchase_price": 153.0, "discount": 50.0, "pack_size": 1.0, "last_updated": today_str},
            {"main_material": "BLIND - SIGNAL", "sub_material": 'BLIND FOR CABLE GLAND 1/2" NPT', "purchase_price": 133.0, "discount": 0.0, "pack_size": 1.0, "last_updated": today_str},
        ]
    )
    save_mastersheet(starter, sync_cloud=False, auto_stamp=False)
    return starter


def save_mastersheet(df: pd.DataFrame, sync_cloud: bool = True, auto_stamp: bool = True, audit_reason: str = "Mastersheet Edit") -> None:
    cleaned = clean_master_df(df)
    if auto_stamp:
        today_str = date.today().strftime("%Y-%m-%d")
        old_map = {}
        if os.path.exists(DB_FILE):
            try:
                old_df = clean_master_df(pd.read_csv(DB_FILE, encoding="utf-8-sig"))
                for _, r in old_df.iterrows():
                    old_map[strict_alnum_key(r["sub_material"])] = (
                        float(r["purchase_price"]),
                        float(r["discount"]),
                        str(r["last_updated"]).strip(),
                    )
            except Exception:
                old_map = {}

        new_dates = []
        for _, r in cleaned.iterrows():
            k = strict_alnum_key(r["sub_material"])
            cur_dt = str(r["last_updated"]).strip()
            p_now, d_now = float(r["purchase_price"]), float(r["discount"])
            if k not in old_map:
                new_dates.append(cur_dt if cur_dt else (today_str if p_now > 0 else ""))
            else:
                p_old, d_old, dt_old = old_map[k]
                if abs(p_now - p_old) > 1e-6 or abs(d_now - d_old) > 1e-6:
                    new_dates.append(today_str)
                else:
                    new_dates.append(cur_dt if cur_dt else dt_old)
        cleaned["last_updated"] = new_dates

    if sync_cloud and os.path.exists(DB_FILE):
        try:
            prev_df = clean_master_df(pd.read_csv(DB_FILE, encoding="utf-8-sig"))
            audit_rows = diff_mastersheet_for_audit(prev_df, cleaned, reason=audit_reason)
            if audit_rows:
                append_audit_log(audit_rows, sync_cloud=True)
        except Exception:
            pass

    cleaned.to_csv(DB_FILE, index=False, encoding="utf-8-sig")
    if sync_cloud:
        cfg = load_cloud_config()
        if cfg.get("enabled") and cfg.get("auto_sync") and HAS_GSPREAD:
            try:
                push_df_to_gsheet(cleaned, "Mastersheet", cfg)
            except Exception as e:
                st.toast(f"Cloud sync warning (Mastersheet): {e}", icon="⚠️")


def load_aliases() -> pd.DataFrame:
    if os.path.exists(ALIAS_FILE):
        try:
            df = pd.read_csv(ALIAS_FILE, encoding="utf-8-sig")
            for c in ALIAS_COLS:
                if c not in df.columns:
                    df[c] = ""
            df = df[ALIAS_COLS].fillna("").astype(str)
            return df[df["bom_strict_key"] != ""].drop_duplicates(subset=["bom_strict_key"], keep="last").reset_index(drop=True)
        except Exception:
            pass
    return pd.DataFrame(columns=ALIAS_COLS)


def save_aliases(df: pd.DataFrame, sync_cloud: bool = True) -> None:
    out = df.copy()
    for c in ALIAS_COLS:
        if c not in out.columns:
            out[c] = ""
    out = out[ALIAS_COLS].fillna("").astype(str)
    out = out[out["bom_strict_key"] != ""].drop_duplicates(subset=["bom_strict_key"], keep="last").reset_index(drop=True)
    out.to_csv(ALIAS_FILE, index=False, encoding="utf-8-sig")
    if sync_cloud:
        cfg = load_cloud_config()
        if cfg.get("enabled") and cfg.get("auto_sync") and HAS_GSPREAD:
            try:
                push_df_to_gsheet(out, "Alias_Memory", cfg)
            except Exception as e:
                st.toast(f"Cloud sync warning (Alias): {e}", icon="⚠️")


def learn_aliases(new_pairs: list) -> int:
    if not new_pairs:
        return 0
    existing = load_aliases()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    add_rows = []
    for p in new_pairs:
        bk = strict_alnum_key(p["bom_sub"])
        mk = strict_alnum_key(p["master_sub"])
        if bk and mk and bk != mk:
            add_rows.append(
                {
                    "bom_strict_key": bk,
                    "bom_sample_name": p["bom_sub"],
                    "master_strict_key": mk,
                    "master_sub_material": p["master_sub"],
                    "created_at": now_str,
                }
            )
    if not add_rows:
        return 0
    combined = pd.concat([existing, pd.DataFrame(add_rows)], ignore_index=True)
    save_aliases(combined)
    return len(add_rows)


def load_history() -> list:
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, list) else []
        except Exception:
            return []
    return []


def save_history(history: list, sync_cloud: bool = True) -> None:
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(history, f, indent=2, ensure_ascii=False)
    if sync_cloud:
        cfg = load_cloud_config()
        if cfg.get("enabled") and cfg.get("auto_sync") and HAS_GSPREAD:
            try:
                push_history_to_gsheet(history, cfg)
            except Exception as e:
                st.toast(f"Cloud sync warning (History): {e}", icon="⚠️")


# ============================================================
# 🏭 LIVE STORE STOCK DATABASE & SPLIT ENGINE
# ============================================================
def clean_stock_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    rename_map = {}
    for col in df.columns:
        c = str(col).strip().lower().replace(" ", "_")
        # NOTE: bin/rack/loc is checked first and "categ" (not "cat") is used, because
        # "bin_location" contains the letters "cat" and would otherwise be mapped to main_material.
        if "bin" in c or "rack" in c or "loc" in c:
            rename_map[col] = "bin_location"
        elif "main" in c or "categ" in c:
            rename_map[col] = "main_material"
        elif "sub" in c or "desc" in c or "item" in c:
            rename_map[col] = "sub_material"
        elif "avail" in c or "stock" in c or "qty" in c:
            rename_map[col] = "available_qty"
        elif "date" in c or "updated" in c:
            rename_map[col] = "last_updated"
    df = df.rename(columns=rename_map)

    for col in STOCK_COLS:
        if col not in df.columns:
            df[col] = 0.0 if col == "available_qty" else ""

    df = df[STOCK_COLS]
    df["main_material"] = df["main_material"].fillna("").astype(str).str.strip()
    df["sub_material"] = df["sub_material"].fillna("").astype(str).str.strip()
    df["available_qty"] = pd.to_numeric(df["available_qty"], errors="coerce").fillna(0.0).clip(lower=0.0)
    df["bin_location"] = df["bin_location"].fillna("").astype(str).str.strip()
    df["last_updated"] = df["last_updated"].fillna("").astype(str).str.strip()
    return df[df["sub_material"] != ""].reset_index(drop=True)


def load_store_stock() -> pd.DataFrame:
    if os.path.exists(STOCK_FILE):
        try:
            return clean_stock_df(pd.read_csv(STOCK_FILE, encoding="utf-8-sig"))
        except Exception:
            pass
    return pd.DataFrame(columns=STOCK_COLS)


def save_store_stock(df: pd.DataFrame, sync_cloud: bool = True) -> None:
    cleaned = clean_stock_df(df)
    today_str = date.today().strftime("%Y-%m-%d")
    cleaned["last_updated"] = cleaned["last_updated"].apply(lambda x: x if str(x).strip() else today_str)
    cleaned.to_csv(STOCK_FILE, index=False, encoding="utf-8-sig")
    if sync_cloud:
        cfg = load_cloud_config()
        if cfg.get("enabled") and cfg.get("auto_sync") and HAS_GSPREAD:
            try:
                push_df_to_gsheet(cleaned, "Store_Stock", cfg)
            except Exception as e:
                st.toast(f"Cloud sync warning (Store_Stock): {e}", icon="⚠️")


def compute_stock_split(calc_df: pd.DataFrame, stock_df: pd.DataFrame):
    st_clean = clean_stock_df(stock_df) if not stock_df.empty else pd.DataFrame(columns=STOCK_COLS)
    st_clean["_k"] = st_clean["sub_material"].apply(strict_alnum_key)
    stock_map = (
        st_clean.groupby("_k", as_index=True)
        .agg(available_qty=("available_qty", "sum"), bin_location=("bin_location", "first"))
        .to_dict(orient="index")
        if not st_clean.empty
        else {}
    )

    rows = []
    for _, r in calc_df.iterrows():
        req_qty = float(r.get("purchase_qty", r.get("qty", 0.0)))
        net_p_unit = float(r.get("Net Purchase Unit", r.get("purchase_price", 0.0)))
        k = strict_alnum_key(r["sub_material"])
        st_info = stock_map.get(k, {"available_qty": 0.0, "bin_location": "-"})
        avail = float(st_info["available_qty"])
        issue_qty = min(req_qty, avail)
        buy_qty = max(0.0, req_qty - issue_qty)
        rem_after = max(0.0, avail - issue_qty)

        status = "🟢 Full Stock" if buy_qty <= 0 else ("🟡 Partial Stock" if issue_qty > 0 else "🔴 Buy Full Qty")
        rows.append({
            "Stock Status": status,
            "Main Material": r["main_material"],
            "Sub Material": r["sub_material"],
            "Bin / Rack": st_info.get("bin_location") or "-",
            "Required QTY": req_qty,
            "Available Stock": avail,
            "Issue from Store": issue_qty,
            "Shortfall to Buy": buy_qty,
            "Stock Left After": rem_after,
            "Net Purchase Unit": round(net_p_unit, 2),
            "Cash Saved (Store)": round(issue_qty * net_p_unit, 2),
            "Fresh Buy Cost": round(buy_qty * net_p_unit, 2),
        })

    split_df = pd.DataFrame(rows)
    stock_summary = {
        "full_stock_items": int((split_df["Stock Status"] == "🟢 Full Stock").sum()),
        "partial_stock_items": int((split_df["Stock Status"] == "🟡 Partial Stock").sum()),
        "buy_full_items": int((split_df["Stock Status"] == "🔴 Buy Full Qty").sum()),
        "total_cash_saved": float(split_df["Cash Saved (Store)"].sum()),
        "total_fresh_buy": float(split_df["Fresh Buy Cost"].sum()),
    }
    return split_df, stock_summary


def build_stock_split_excel(split_df: pd.DataFrame, meta: dict) -> io.BytesIO:
    wb = openpyxl.Workbook()
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, color="000000")
    font_bold = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    thin = Side(style="thin", color="BFBFBF")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    def write_sheet(ws, title_text, df_sub):
        ws.cell(row=1, column=1, value=title_text).font = font_bold
        ws.row_dimensions[1].height = 24
        cols = list(df_sub.columns)
        for ci, col_name in enumerate(cols, start=1):
            c = ws.cell(row=3, column=ci, value=col_name)
            c.font = font_hdr
            c.fill = fill_hdr
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = bdr
        ws.row_dimensions[3].height = 22
        for ri, (_, r) in enumerate(df_sub.iterrows(), start=4):
            for ci, col_name in enumerate(cols, start=1):
                c = ws.cell(row=ri, column=ci, value=r[col_name])
                c.font = font_data
                c.border = bdr
                if isinstance(r[col_name], (int, float)):
                    c.number_format = "#,##0.##"
                    c.alignment = Alignment(horizontal="right")
        for ci in range(1, len(cols) + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 38 if cols[ci - 1] == "Sub Material" else 18
        ws.freeze_panes = "A4"

    ws1 = wb.active
    ws1.title = "Full_Stock_Split"
    write_sheet(ws1, f"STORE STOCK VS. PROCUREMENT SPLIT — Annexure {meta.get('annexure_no', '')} ({meta.get('customer', '')})", split_df)

    issue_df = split_df[split_df["Issue from Store"] > 0][
        ["Main Material", "Sub Material", "Bin / Rack", "Required QTY", "Available Stock", "Issue from Store", "Stock Left After", "Cash Saved (Store)"]
    ]
    write_sheet(wb.create_sheet("Store_Issue_Slip"), f"STORE MATERIAL ISSUE SLIP — Annexure {meta.get('annexure_no', '')}", issue_df)

    buy_df = split_df[split_df["Shortfall to Buy"] > 0][
        ["Main Material", "Sub Material", "Required QTY", "Issue from Store", "Shortfall to Buy", "Net Purchase Unit", "Fresh Buy Cost"]
    ]
    write_sheet(wb.create_sheet("Purchase_Indent_ToBuy"), f"PURCHASE INDENT (SHORTFALL TO BUY) — Annexure {meta.get('annexure_no', '')}", buy_df)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def get_next_revision(annexure_no: str, history: list) -> int:
    revs = [int(h.get("revision", 0)) for h in history if str(h.get("annexure_no", "")).strip() == str(annexure_no).strip()]
    return (max(revs) + 1) if revs else 0


# ============================================================
# MULTI-FORMAT BOM PARSER + HEADER METADATA EXTRACTOR
# ============================================================
def extract_qty(val) -> float:
    if pd.isna(val):
        return 0.0
    s = str(val).strip()
    if not s or s.upper() in ("NA", "N/A", "-", "--", "NIL", "NONE", "NULL", "#ERROR!", "#REF!", "#VALUE!"):
        return 0.0
    m = re.search(r"(\d+(?:\.\d+)?)", s.replace(",", ""))
    if m:
        return float(m.group(1))
    # Treat unit-only quantities like "Lot", "Set", "Lump Sum" as 1
    if re.search(r"\b(LOT|SET|LUMP\s*SUM|LS)\b", s, re.IGNORECASE):
        return 1.0
    return 0.0


def parse_bom_dataframe(df_raw: pd.DataFrame, source_label: str = "", row_numbers=None):
    empty_meta = {"project": "", "customer": "", "location": "", "job_no": ""}
    if df_raw is None or df_raw.empty:
        return pd.DataFrame(columns=["main_material", "sub_material", "qty", "source"]), empty_meta

    df_raw = df_raw.reset_index(drop=True)
    if row_numbers is None:
        row_numbers = list(range(1, len(df_raw) + 1))

    header_idx = None
    col_map = {}

    for idx, row in df_raw.iterrows():
        vals = [str(v).strip().lower() for v in row.tolist()]
        desc_col = next(
            (i for i, v in enumerate(vals) if any(k in v for k in ["description", "sub_material", "sub material", "item name", "particular", "material name", "component"])),
            None,
        )
        # Prefer "Total Qty" if both "Qty" and "Total Qty" columns exist
        total_qty_col = next((i for i, v in enumerate(vals) if "total" in v and any(k in v for k in ["qty", "quantity"])), None)
        qty_col = total_qty_col if total_qty_col is not None else next(
            (i for i, v in enumerate(vals) if any(k in v for k in ["qty", "quantity", "nos", "count"])),
            None,
        )
        if desc_col is not None and qty_col is not None:
            header_idx = idx
            sr_col = next((i for i, v in enumerate(vals) if any(k in v for k in ["sr", "sl", "s.no", "no."])), 0)
            main_col = next(
                (i for i, v in enumerate(vals) if any(k in v for k in ["main_material", "main material", "category", "group", "head"])),
                None,
            )
            fallback_qty_col = next((i for i, v in enumerate(vals) if i != qty_col and any(k in v for k in ["qty", "quantity"])), None)
            col_map = {"sr": sr_col, "desc": desc_col, "qty": qty_col, "qty_fallback": fallback_qty_col, "main": main_col}
            break

    if header_idx is None:
        return pd.DataFrame(columns=["main_material", "sub_material", "qty", "source"]), empty_meta

    meta = dict(empty_meta)
    for idx in range(header_idx):
        cells = [str(v).strip() for v in df_raw.iloc[idx].tolist() if pd.notna(v) and str(v).strip() != ""]
        row_text = " | ".join(cells)
        for c in cells:
            m_proj = re.search(r"PROJECT\s*[:\-]\s*(.+)", c, re.IGNORECASE)
            if m_proj and not meta["project"]:
                meta["project"] = m_proj.group(1).strip()
            m_cust = re.search(r"CUSTOMER\s*[:\-]\s*(.+)", c, re.IGNORECASE)
            if m_cust and not meta["customer"]:
                meta["customer"] = m_cust.group(1).strip()
            m_loc = re.search(r"LOCATION\s*[:\-]\s*(.+)", c, re.IGNORECASE)
            if m_loc and not meta["location"]:
                meta["location"] = m_loc.group(1).strip()
        m_job = re.search(r"(?:JOB\s*NO|ANNEXURE|QUOTATION\s*NO)[^\d]*(\d{4,})", row_text, re.IGNORECASE)
        if m_job and not meta["job_no"]:
            meta["job_no"] = m_job.group(1)

    items = []
    current_main = "GENERAL"

    for idx in range(header_idx + 1, len(df_raw)):
        row = df_raw.iloc[idx]
        orig_row_no = row_numbers[idx]
        sr_val = "" if col_map["sr"] >= len(row) or pd.isna(row.iloc[col_map["sr"]]) else str(row.iloc[col_map["sr"]]).strip()
        desc_val = "" if col_map["desc"] >= len(row) or pd.isna(row.iloc[col_map["desc"]]) else str(row.iloc[col_map["desc"]]).strip()
        qty_raw = row.iloc[col_map["qty"]] if col_map["qty"] < len(row) else None
        if (pd.isna(qty_raw) or str(qty_raw).strip() == "") and col_map["qty_fallback"] is not None:
            qty_raw = row.iloc[col_map["qty_fallback"]]

        qty_is_blank = pd.isna(qty_raw) or str(qty_raw).strip() == ""

        if desc_val.upper() in ("TOTAL", "GRAND TOTAL") or sr_val.upper() in ("TOTAL", "GRAND TOTAL"):
            continue

        row_source = f"{source_label} (Row {orig_row_no})"

        if col_map["main"] is not None:
            main_val = "" if pd.isna(row.iloc[col_map["main"]]) else str(row.iloc[col_map["main"]]).strip()
            if main_val:
                current_main = main_val
            if desc_val:
                items.append({"main_material": current_main, "sub_material": desc_val, "qty": extract_qty(qty_raw), "source": row_source})
        else:
            sr_is_numeric = bool(re.match(r"^\d+(?:\.\d+)?$", sr_val))
            # 1) Category placed in Sr.No column with empty Description
            if sr_val and not sr_is_numeric and not desc_val:
                current_main = sr_val
                continue
            # 2) Lettered section header (e.g., Sr="A", Desc="CABLE GLANDS...", Qty blank)
            if sr_val and not sr_is_numeric and desc_val and qty_is_blank:
                current_main = desc_val
                continue
            # 3) Category placed in Description with blank Sr.No and blank Qty
            if not sr_val and desc_val and qty_is_blank:
                current_main = desc_val
                continue
            if desc_val:
                items.append({"main_material": current_main, "sub_material": desc_val, "qty": extract_qty(qty_raw), "source": row_source})

    return pd.DataFrame(items), meta


def filter_bom_sources(all_sources: dict, only_bom_named: bool = True) -> dict:
    """
    Case-insensitive 'bom' detector:
      - If a multi-sheet file has >=1 tab containing 'bom', keeps ONLY those tabs (skips Quotation/Front Page/etc.).
      - Otherwise keeps sheets if the file name itself contains 'bom' (e.g. 'BOM - EA Aryavarta.xlsx → Sundry items').
    """
    if not only_bom_named:
        return all_sources
    by_file = {}
    for label, val in all_sources.items():
        fname = label.split(" → ")[0]
        by_file.setdefault(fname, []).append((label, val))

    filtered = {}
    for fname, entries in by_file.items():
        tab_bom = [
            (lbl, v) for lbl, v in entries
            if " → " in lbl and "bom" in lbl.split(" → ", 1)[1].lower()
        ]
        if tab_bom:
            for lbl, v in tab_bom:
                filtered[lbl] = v
        elif "bom" in fname.lower():
            for lbl, v in entries:
                filtered[lbl] = v
    return filtered


# ============================================================
# 💬 WHATSAPP / RAW TEXT INQUIRY PARSER ENGINE
# ============================================================
WA_UNIT_PATTERN = r"(?:nos\.?|no\.?|pcs\.?|pce\.?|pieces?|pkts?\.?|packets?|packs?|coils?|mtrs?\.?|meters?|m|lots?|sets?|rolls?|boxes?|box|ea|each|units?)"


def infer_main_material(desc: str) -> str:
    u = str(desc).upper()
    if any(k in u for k in ("GLAND", "PG-", "PG ", "PG11", "PG13", "CBW", "CIW")):
        return "CABLE GLANDS"
    if any(k in u for k in ("REDUCER", "ADAPTOR", "ADAPTER")):
        return "REDUCER - ADAPTOR"
    if any(k in u for k in ("BLIND", "STOPPING PLUG", "PLUG")):
        return "BLINDS"
    if any(k in u for k in ("HOOD", "SHROUD")):
        return "RUBBER HOODS"
    if any(k in u for k in ("LUG", "RING TERMINAL", "FORK", "EARTH RING", "ET 20", "ET20")):
        return "LUGS & EARTHING"
    if any(k in u for k in ("FERRULE", "TAG", "LABEL")):
        return "FERRULES & LABELS"
    if "SLEEVE" in u:
        return "SLEEVES"
    if any(k in u for k in ("TIE", "CABLE TIE")):
        return "CABLE TIE"
    if "TAPE" in u:
        return "MISCELLANEOUS"
    return "WHATSAPP INQUIRY"


def parse_whatsapp_inquiry(raw_text: str) -> pd.DataFrame:
    """
    Converts unstructured WhatsApp / Email sundry lists into a standard BOM DataFrame.
    Handles leading qty ('25 nos M20 gland'), trailing qty ('M20 gland - 25 nos'),
    parenthesized qty ('Tie 300mm (5 pkt)'), 'Lot' items, commas, semicolons & timestamps.
    """
    if not raw_text or not raw_text.strip():
        return pd.DataFrame(columns=["main_material", "sub_material", "qty", "source"])

    raw_lines = []
    for line in raw_text.splitlines():
        line = line.strip()
        if not line:
            continue
        # Strip WhatsApp timestamp/sender prefix: "[10:45 AM] Rajesh: "
        line = re.sub(r"^\[?[\d/\-.,:\s]+(?:AM|PM|am|pm)?\]?\s*(?:-\s*)?[^:\n]{1,35}:\s+", "", line)
        # Skip greetings/headers with no numbers
        if re.match(r"^(?:hi|hello|dear|sir|madam|please|pls|kindly|urgent|thanks|thank you|regards|send quote|quote for)\b", line, re.I) and not re.search(r"\d", line):
            continue
        for part in re.split(r"[;]+", line):
            part = part.strip()
            if not part:
                continue
            comma_parts = [p.strip() for p in part.split(",") if p.strip()]
            if len(comma_parts) > 1 and sum(
                1 for p in comma_parts
                if re.search(rf"(?:^\d+\s*{WA_UNIT_PATTERN}?\b|\b\d+\s*{WA_UNIT_PATTERN}$|[-:=]\s*\d+\s*{WA_UNIT_PATTERN}?$)", p, re.I)
            ) >= 2:
                raw_lines.extend(comma_parts)
            else:
                raw_lines.append(part)

    items = []
    for idx, line in enumerate(raw_lines, start=1):
        clean = re.sub(r"^\s*(?:[•\-\*•►▪]+|\(?\d+[\.\)]\s+)", "", line).strip()
        if not clean:
            continue

        qty, desc = None, clean
        m_trail_sep = re.search(rf"^(.*?)\s*[-:=–—]+\s*(\d+(?:\.\d+)?)\s*{WA_UNIT_PATTERN}?\s*$", clean, re.I)
        m_trail_par = re.search(rf"^(.*?)\s*\(\s*(?:qty[:\s]*)?(\d+(?:\.\d+)?)\s*{WA_UNIT_PATTERN}?\s*\)\s*$", clean, re.I)
        m_trail_unit = re.search(rf"^(.*?)\s+(\d+(?:\.\d+)?)\s*{WA_UNIT_PATTERN}\s*$", clean, re.I)
        m_lead_unit = re.search(rf"^(\d+(?:\.\d+)?)\s*(?:{WA_UNIT_PATTERN}|x|\*)\s+(?:of\s+)?(.+)$", clean, re.I)
        m_lead_bare = re.search(r"^(\d+(?:\.\d+)?)\s+([A-Za-z].+)$", clean)
        m_lot = re.search(r"^(.*?)\s*[-:=–—]?\s*\b(lot|set|lump\s*sum|ls)\b\s*$", clean, re.I)

        if m_trail_sep and m_trail_sep.group(1).strip():
            desc, qty = m_trail_sep.group(1).strip(), float(m_trail_sep.group(2))
        elif m_trail_par and m_trail_par.group(1).strip() and not re.search(r"ties\s*/\s*pack", clean, re.I):
            desc, qty = m_trail_par.group(1).strip(), float(m_trail_par.group(2))
        elif m_trail_unit and m_trail_unit.group(1).strip():
            desc, qty = m_trail_unit.group(1).strip(), float(m_trail_unit.group(2))
        elif m_lead_unit and m_lead_unit.group(2).strip():
            qty, desc = float(m_lead_unit.group(1)), m_lead_unit.group(2).strip()
        elif m_lead_bare and not re.match(r"^(?:c|p|mm|sq|core)\b", m_lead_bare.group(2), re.I):
            qty, desc = float(m_lead_bare.group(1)), m_lead_bare.group(2).strip()
        elif m_lot and m_lot.group(1).strip():
            desc, qty = m_lot.group(1).strip(), 1.0
        else:
            qty, desc = 1.0, clean

        desc = re.sub(r"[\-:=,\s]+$", "", desc).strip()
        if desc and qty is not None:
            items.append(
                {
                    "main_material": infer_main_material(desc),
                    "sub_material": desc,
                    "qty": qty,
                    "source": f"WhatsApp Inquiry (Line {idx})",
                }
            )
    return pd.DataFrame(items, columns=["main_material", "sub_material", "qty", "source"])


# ============================================================
# 🛡️ AUTOMATED BOM ENGINEERING SANITY AUDIT ENGINE
# ============================================================
def run_bom_sanity_audit(bom_df: pd.DataFrame, calc_df: pd.DataFrame = None, excluded_count: int = 0) -> pd.DataFrame:
    findings = []
    if bom_df is None or bom_df.empty:
        return pd.DataFrame(columns=["Severity", "Check", "Details", "Recommended Action"])

    df = bom_df.copy()
    df["_text"] = (df["main_material"].fillna("").astype(str) + " " + df["sub_material"].fillna("").astype(str)).str.upper()
    df["qty"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0.0)

    # 1. Companion Accessories: Power DC Glands vs Rubber Hoods & Brass Earth Rings
    dc_glands = df[df["_text"].str.contains(r"DOUBLE\s*COMPRESSION|DC\s*GLAND|CBW\d|CIW\d", regex=True)]
    hoods_sep = df[df["_text"].str.contains(r"RUBBER\s*HOOD|SHROUD", regex=True) & ~df["_text"].str.contains(r"GLAND", regex=True)]
    hoods_in_desc = dc_glands["_text"].str.contains(r"WITH.*HOOD|RUBBER\s*HOOD", regex=True).any()
    earth_rings = df[df["_text"].str.contains(r"EARTH\s*RING|ET\s*\d+", regex=True)]

    tot_dc = float(dc_glands["qty"].sum())
    tot_hood = float(hoods_sep["qty"].sum())
    tot_et = float(earth_rings["qty"].sum())

    if tot_dc > 0 and tot_hood == 0 and not hoods_in_desc:
        findings.append({
            "Severity": "🟠 Warning",
            "Check": "Missing Rubber Hoods",
            "Details": f"Found {tot_dc:g} Double Compression / Power Glands, but 0 Rubber Hoods (and glands don't specify 'with hood').",
            "Recommended Action": "Verify whether PVC/Rubber hoods are included with glands or must be quoted separately.",
        })
    elif tot_dc > 0 and tot_hood > 0 and abs(tot_dc - tot_hood) / max(tot_dc, 1) > 0.25:
        findings.append({
            "Severity": "🔵 Info",
            "Check": "Gland vs. Hood Qty Gap",
            "Details": f"Power Glands = {tot_dc:g} vs. Separate Rubber Hoods = {tot_hood:g}.",
            "Recommended Action": "Confirm if partial glands already include hoods or if hood qty has a typo.",
        })

    if tot_dc >= 10 and tot_et == 0:
        findings.append({
            "Severity": "🟠 Warning",
            "Check": "Missing Brass Earth Rings",
            "Details": f"Found {tot_dc:g} armoured power glands, but 0 Brass Earth Rings (ET20/ET25/etc.).",
            "Recommended Action": "Check with electrical design if gland earthing tags are needed.",
        })

    # 2. Outlier / Suspicious Quantities
    for _, r in df.iterrows():
        q = float(r["qty"])
        txt = r["_text"]
        sub = r["sub_material"]
        if any(k in txt for k in ("GLAND", "REDUCER", "ADAPTOR", "BLIND", "HOOD")) and q >= 500:
            findings.append({
                "Severity": "🔴 High",
                "Check": "Outlier Hardware QTY",
                "Details": f"'{sub}' has QTY = {q:g} (>=500 pcs).",
                "Recommended Action": "Check BOM row for column shift or extra zero.",
            })
        elif any(k in txt for k in ("COIL", "100 MTR", "100MTR", "ROLL")) and q >= 25:
            findings.append({
                "Severity": "🔴 High",
                "Check": "Outlier Coil/Roll QTY",
                "Details": f"'{sub}' has QTY = {q:g} coils/rolls.",
                "Recommended Action": "Confirm whether meters were entered instead of coil count.",
            })
        elif any(k in txt for k in ("LUG", "TERMINAL", "FERRULE")) and q >= 10000:
            findings.append({
                "Severity": "🟠 Warning",
                "Check": "Very High Consumable QTY",
                "Details": f"'{sub}' has QTY = {q:g}.",
                "Recommended Action": "Confirm qty & pack conversion before quoting.",
            })

    # 3. Lot / Printing / Drawing-based Items
    lot_items = df[df["_text"].str.contains(r"\bLOT\b|CROSS\s*FERRUL|AS\s*PER\s*DRG|PRINTING", regex=True)]
    if not lot_items.empty:
        findings.append({
            "Severity": "🟠 Warning",
            "Check": "Lump-Sum / Lot Items",
            "Details": f"{len(lot_items)} item(s) are Lot/Printing/Drawing-based (e.g., '{lot_items.iloc[0]['sub_material'][:55]}').",
            "Recommended Action": "Confirm lump-sum purchase cost manually rather than per-piece rate.",
        })

    # 4. Excluded Unmatched Items
    if excluded_count > 0:
        findings.append({
            "Severity": "🔴 High",
            "Check": "Excluded Unmatched Items",
            "Details": f"{excluded_count} BOM item(s) are set to 'No (Exclude)' and omitted from the quotation.",
            "Recommended Action": "Approve close matches or add missing items to Mastersheet to prevent scope gaps.",
        })

    # 5. Pricing Checks on Included Quotation Items
    if calc_df is not None and not calc_df.empty:
        zero_p = calc_df[calc_df["purchase_price"] <= 0]
        if not zero_p.empty:
            findings.append({
                "Severity": "🔴 High",
                "Check": "Zero-Price Quoted Items",
                "Details": f"{len(zero_p)} included item(s) have Purchase Price = ₹0.00.",
                "Recommended Action": "Update prices in the editable table or export a Vendor RFQ.",
            })
        high_p = calc_df[calc_df["purchase_price"] >= 15000]
        for _, hr in high_p.iterrows():
            findings.append({
                "Severity": "🟠 Warning",
                "Check": "Unusually High Unit Rate",
                "Details": f"'{hr['sub_material']}' has unit Purchase Price = ₹{hr['purchase_price']:,.2f}.",
                "Recommended Action": "Verify unit rate isn't a total lot/pack price.",
            })

    return pd.DataFrame(findings, columns=["Severity", "Check", "Details", "Recommended Action"])


def read_excel_visible_only(raw_bytes: bytes, fname: str, ignore_hidden: bool = True):
    results = {}
    hidden_rows_skipped = 0
    hidden_sheets_skipped = 0

    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=False)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ignore_hidden and ws.sheet_state != "visible":
            hidden_sheets_skipped += 1
            continue

        visible_cols = []
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            col_dim = ws.column_dimensions.get(col_letter)
            if ignore_hidden and col_dim is not None and col_dim.hidden:
                continue
            visible_cols.append(col_idx)

        rows_data = []
        orig_row_nums = []
        for row_idx in range(1, ws.max_row + 1):
            row_dim = ws.row_dimensions.get(row_idx)
            if ignore_hidden and row_dim is not None and row_dim.hidden:
                hidden_rows_skipped += 1
                continue
            row_vals = [ws.cell(row=row_idx, column=c).value for c in visible_cols]
            if any(v is not None and str(v).strip() != "" for v in row_vals):
                rows_data.append(row_vals)
                orig_row_nums.append(row_idx)

        if rows_data:
            df_raw = pd.DataFrame(rows_data)
            parsed, meta = parse_bom_dataframe(df_raw, source_label=f"{fname} [{sheet_name}]", row_numbers=orig_row_nums)
            if not parsed.empty:
                results[f"{fname} → {sheet_name}"] = (parsed, meta)
    wb.close()
    return results, hidden_rows_skipped, hidden_sheets_skipped


def read_any_bom_file(uploaded_file, ignore_hidden: bool = True):
    fname = uploaded_file.name
    ext = os.path.splitext(fname)[1].lower()
    raw_bytes = uploaded_file.getvalue()
    results = {}
    hidden_rows_skipped = 0
    hidden_sheets_skipped = 0

    if ext in (".xlsx", ".xlsm"):
        results, hidden_rows_skipped, hidden_sheets_skipped = read_excel_visible_only(raw_bytes, fname, ignore_hidden=ignore_hidden)
    elif ext == ".xls":
        xls = pd.ExcelFile(io.BytesIO(raw_bytes), engine="xlrd")
        for sheet in xls.sheet_names:
            try:
                df_raw = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=sheet, header=None, engine="xlrd")
                parsed, meta = parse_bom_dataframe(df_raw, source_label=f"{fname} [{sheet}]")
                if not parsed.empty:
                    results[f"{fname} → {sheet}"] = (parsed, meta)
            except Exception:
                continue
    elif ext in (".csv", ".tsv", ".txt"):
        df_raw = None
        for enc in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                sep = "\t" if ext == ".tsv" else None
                df_raw = pd.read_csv(io.BytesIO(raw_bytes), header=None, encoding=enc, sep=sep, engine="python", on_bad_lines="skip")
                break
            except Exception:
                continue
        if df_raw is not None:
            parsed, meta = parse_bom_dataframe(df_raw, source_label=fname)
            if not parsed.empty:
                results[fname] = (parsed, meta)
    elif ext == ".pdf":
        all_rows = []
        with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
            for page in pdf.pages:
                for tbl in (page.extract_tables() or []):
                    for r in tbl:
                        if r and any(cell and str(cell).strip() for cell in r):
                            all_rows.append([str(c).replace("\n", " ").strip() if c else "" for c in r])
        if all_rows:
            max_cols = max(len(r) for r in all_rows)
            df_raw = pd.DataFrame([r + [""] * (max_cols - len(r)) for r in all_rows])
            parsed, meta = parse_bom_dataframe(df_raw, source_label=fname)
            if not parsed.empty:
                results[fname] = (parsed, meta)
    elif ext == ".docx":
        doc = Document(io.BytesIO(raw_bytes))
        all_rows = []
        for tbl in doc.tables:
            for row in tbl.rows:
                vals = [c.text.replace("\n", " ").strip() for c in row.cells]
                if any(vals):
                    all_rows.append(vals)
        if all_rows:
            max_cols = max(len(r) for r in all_rows)
            df_raw = pd.DataFrame([r + [""] * (max_cols - len(r)) for r in all_rows])
            parsed, meta = parse_bom_dataframe(df_raw, source_label=fname)
            if not parsed.empty:
                results[fname] = (parsed, meta)

    m = re.search(r"(\d{6,})", fname)
    fname_job = m.group(1) if m else ""
    for k, (df_p, meta) in results.items():
        if not meta.get("job_no") and fname_job:
            meta["job_no"] = fname_job
            results[k] = (df_p, meta)

    return results, hidden_rows_skipped, hidden_sheets_skipped


# ============================================================
# STALE-RATE RADAR, MOQ/WASTAGE BUFFER & REVERSE-BUDGET ENGINES
# ============================================================
def check_rate_freshness(date_str: str, max_age_days: int = 60):
    """Returns (badge_text, age_days_or_None, is_stale_bool)."""
    s = str(date_str or "").strip()
    if not s or s.lower() in ("nan", "none", "nat"):
        return "⚪ Undated", None, True
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            dt = datetime.strptime(s[:10], fmt).date()
            age = max(0, (date.today() - dt).days)
            if age > max_age_days:
                return f"🟠 Stale ({age}d old)", age, True
            return f"🟢 Fresh ({age}d)", age, False
        except ValueError:
            continue
    return "⚪ Invalid Date", None, True


def build_stale_rfq_excel(stale_df: pd.DataFrame) -> io.BytesIO:
    """Exports stale/undated BOM items into a clean Vendor RFQ Excel sheet."""
    cols = [c for c in ["main_material", "sub_material", "qty", "purchase_price", "discount", "last_updated", "Rate Status"] if c in stale_df.columns]
    out_df = stale_df[cols].copy()
    out_df["Vendor Latest Rate (INR)"] = ""
    out_df["Vendor Discount (%)"] = ""
    out_df["Delivery / Remarks"] = ""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out_df.to_excel(writer, index=False, sheet_name="Rate_Verification_RFQ")
    buf.seek(0)
    return buf


def apply_moq_and_wastage(
    df: pd.DataFrame,
    wastage_by_cat: dict,
    enable_wastage: bool,
    enable_moq: bool,
    pass_buffer_to_customer: bool,
) -> pd.DataFrame:
    """
    Applies optional category wastage % and pack-size/MOQ rounding.
    - If pass_buffer_to_customer=True: customer QTY & vendor purchase QTY both use buffered/rounded qty.
    - If pass_buffer_to_customer=False: customer sees exact BOM qty, while internal purchase cost absorbs extra packs/wastage.
    """
    out = df.copy()
    out["bom_qty"] = pd.to_numeric(out["qty"], errors="coerce").fillna(0.0)
    if "pack_size" not in out.columns:
        out["pack_size"] = 1.0
    out["pack_size"] = pd.to_numeric(out["pack_size"], errors="coerce").fillna(1.0).clip(lower=1.0)

    buy_qtys, packs_list, waste_list = [], [], []
    for _, r in out.iterrows():
        q = float(r["bom_qty"])
        cat = str(r.get("main_material", ""))
        ps = float(r["pack_size"])
        w_pct = float(wastage_by_cat.get(cat, 0.0)) if enable_wastage else 0.0
        waste_list.append(w_pct)

        q_buf = q * (1.0 + w_pct / 100.0)
        if enable_wastage and w_pct > 0 and q_buf > 0:
            q_buf = float(math.ceil(q_buf))

        if enable_moq and ps > 1.0 and q_buf > 0:
            n_packs = math.ceil(q_buf / ps)
            q_order = float(n_packs * ps)
        else:
            n_packs = math.ceil(q_buf / ps) if (ps > 0 and q_buf > 0) else 0
            q_order = q_buf

        buy_qtys.append(q_order)
        packs_list.append(n_packs)

    out["wastage_pct"] = waste_list
    out["purchase_qty"] = buy_qtys
    out["packs_needed"] = packs_list
    out["extra_buffer_qty"] = out["purchase_qty"] - out["bom_qty"]
    out["qty"] = out["purchase_qty"] if pass_buffer_to_customer else out["bom_qty"]
    return out


def simulate_reverse_budget(
    summary: dict,
    target_value: float,
    target_is_grand: bool = True,
    floor_margin_pct: float = 8.0,
) -> dict:
    """
    Reverse-solves Profit % (Cell L2) required to match a client's target Basic or Grand Total.
    Works accurately in both normal mode and Internal-MOQ-Buffer mode.
    """
    sell_base = float(summary.get("sell_base_total", summary.get("total_purchase", 0.0)))
    total_purchase = float(summary.get("total_purchase", 0.0))
    pf_pct = float(summary.get("pf_pct", 0.0))
    gst_pct = float(summary.get("gst_pct", 18.0))

    if sell_base <= 0 or total_purchase <= 0:
        return {"error": "Cannot simulate while Purchase Cost is ₹0. Fill purchase prices first."}

    if target_is_grand:
        denom = (1.0 + pf_pct / 100.0) * (1.0 + gst_pct / 100.0)
        target_basic = target_value / denom
    else:
        target_basic = target_value

    req_profit_pct = ((target_basic / sell_base) - 1.0) * 100.0
    new_net_profit = target_basic - total_purchase
    true_margin_pct = (new_net_profit / total_purchase) * 100.0
    new_grand = target_basic * (1.0 + pf_pct / 100.0) * (1.0 + gst_pct / 100.0)

    if new_net_profit < 0 or true_margin_pct < 0:
        status = "LOSS"
    elif true_margin_pct < floor_margin_pct:
        status = "BELOW_FLOOR"
    else:
        status = "SAFE"

    return {
        "target_basic": target_basic,
        "req_profit_pct": req_profit_pct,
        "new_net_profit": new_net_profit,
        "true_margin_pct": true_margin_pct,
        "new_grand": new_grand,
        "status": status,
    }


# ============================================================
# CORRECTED MARGIN & COMMERCIAL CALCULATION ENGINE
# ============================================================
def compute_commercials(items_df: pd.DataFrame, profit_pct: float, pf_pct: float, gst_pct: float):
    """
    Vendor Discount Passed Through to Customer:
      - purchase_price      = Vendor List / Gross Purchase Rate (before discount)
      - discount (%)        = Vendor Discount % received by us AND passed to customer
      - Net Purchase Unit   = purchase_price * (1 - discount / 100)   [Actual vendor cost]
      - Total Purchase      = QTY * Net Purchase Unit                 [Actual total vendor cost]
      - Amnt (Quoted Rate)  = purchase_price * (1 + profit_pct / 100) [Quoted list rate]
      - Net Unit Rate       = Amnt * (1 - discount / 100)             [Net selling rate to customer]
      - Total Amnt          = QTY * Net Unit Rate                     [Total customer amount]
      - Net Profit          = Total Amnt - Total Purchase             [True profit without profit% in cost]
      - Margin %            = (Net Profit / Total Purchase) * 100
    """
    df = items_df.copy()
    df["qty"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0.0)
    df["purchase_qty"] = pd.to_numeric(df["purchase_qty"], errors="coerce").fillna(df["qty"]) if "purchase_qty" in df.columns else df["qty"]
    df["purchase_price"] = pd.to_numeric(df["purchase_price"], errors="coerce").fillna(0.0)
    df["discount"] = pd.to_numeric(df["discount"], errors="coerce").fillna(0.0)

    disc_factor = 1.0 - (df["discount"] / 100.0)

    df["Net Purchase Unit"] = df["purchase_price"] * disc_factor
    df["Total Purchase"] = df["purchase_qty"] * df["Net Purchase Unit"]
    df["_sell_base"] = df["qty"] * df["Net Purchase Unit"]

    df["Amnt"] = df["purchase_price"] * (1.0 + profit_pct / 100.0)
    df["Net Unit Rate"] = df["Amnt"] * disc_factor
    df["Total Amnt"] = df["qty"] * df["Net Unit Rate"]

    df["Net Profit"] = df["Total Amnt"] - df["Total Purchase"]
    df["Margin %"] = df.apply(
        lambda r: (r["Net Profit"] / r["Total Purchase"] * 100.0) if r["Total Purchase"] > 0 else 0.0,
        axis=1,
    )
    df["Loss Alert"] = df.apply(
        lambda r: "🔴 LOSS"
        if (r["purchase_price"] > 0 and r["Net Profit"] < -1e-6)
        else ("⚠️ ₹0 Rate" if r["purchase_price"] == 0 else "✅ OK"),
        axis=1,
    )

    basic_total = float(df["Total Amnt"].sum())
    total_purchase = float(df["Total Purchase"].sum())
    pf_amount = basic_total * (pf_pct / 100.0)
    taxable_total = basic_total + pf_amount
    gst_amount = taxable_total * (gst_pct / 100.0)
    grand_total_incl_gst = taxable_total + gst_amount
    net_profit_total = basic_total - total_purchase
    loss_rows = df[df["Loss Alert"] == "🔴 LOSS"]

    summary = {
        "basic_total": basic_total,
        "total_purchase": total_purchase,
        "sell_base_total": float(df["_sell_base"].sum()),
        "pf_pct": pf_pct,
        "pf_amount": pf_amount,
        "taxable_total": taxable_total,
        "gst_pct": gst_pct,
        "gst_amount": gst_amount,
        "grand_total_incl_gst": grand_total_incl_gst,
        "net_profit_total": net_profit_total,
        "overall_margin_pct": (net_profit_total / total_purchase * 100.0) if total_purchase > 0 else 0.0,
        "loss_item_count": len(loss_rows),
        "loss_total_amount": float(loss_rows["Net Profit"].sum()) if not loss_rows.empty else 0.0,
        "zero_rate_count": int((df["purchase_price"] == 0).sum()),
    }
    return df.drop(columns=["_sell_base"]), summary


# ============================================================
# REVISION COMPARISON ENGINE (REV A vs REV B)
# ============================================================
def compare_revisions(rev_a: dict, rev_b: dict):
    df_a, sum_a = compute_commercials(
        pd.DataFrame(rev_a.get("items", [])),
        float(rev_a.get("profit_pct", 12.0)),
        float(rev_a.get("pf_pct", 0.0)),
        float(rev_a.get("gst_pct", 18.0)),
    )
    df_b, sum_b = compute_commercials(
        pd.DataFrame(rev_b.get("items", [])),
        float(rev_b.get("profit_pct", 12.0)),
        float(rev_b.get("pf_pct", 0.0)),
        float(rev_b.get("gst_pct", 18.0)),
    )

    df_a["_k"] = df_a["sub_material"].apply(strict_alnum_key)
    df_b["_k"] = df_b["sub_material"].apply(strict_alnum_key)

    map_a = df_a.drop_duplicates("_k").set_index("_k").to_dict(orient="index")
    map_b = df_b.drop_duplicates("_k").set_index("_k").to_dict(orient="index")

    ordered_keys = list(dict.fromkeys(df_a["_k"].tolist() + df_b["_k"].tolist()))
    rows = []
    counts = {"Added": 0, "Removed": 0, "Modified": 0, "Unchanged": 0}

    for k in ordered_keys:
        a = map_a.get(k)
        b = map_b.get(k)
        if a and not b:
            counts["Removed"] += 1
            rows.append(
                {
                    "Status": "Removed",
                    "Main Material": a["main_material"],
                    "Sub Material": a["sub_material"],
                    "Old QTY": float(a["qty"]),
                    "New QTY": 0.0,
                    "Old Net Rate": round(float(a["Net Unit Rate"]), 2),
                    "New Net Rate": 0.0,
                    "Old Total": round(float(a["Total Amnt"]), 2),
                    "New Total": 0.0,
                    "Delta (INR)": round(-float(a["Total Amnt"]), 2),
                    "Change Notes": "Item removed in revised quote",
                }
            )
        elif b and not a:
            counts["Added"] += 1
            rows.append(
                {
                    "Status": "Added",
                    "Main Material": b["main_material"],
                    "Sub Material": b["sub_material"],
                    "Old QTY": 0.0,
                    "New QTY": float(b["qty"]),
                    "Old Net Rate": 0.0,
                    "New Net Rate": round(float(b["Net Unit Rate"]), 2),
                    "Old Total": 0.0,
                    "New Total": round(float(b["Total Amnt"]), 2),
                    "Delta (INR)": round(float(b["Total Amnt"]), 2),
                    "Change Notes": "New item added",
                }
            )
        else:
            qty_diff = abs(float(b["qty"]) - float(a["qty"])) > 1e-6
            rate_diff = abs(float(b["Net Unit Rate"]) - float(a["Net Unit Rate"])) > 1e-4
            disc_diff = abs(float(b["discount"]) - float(a["discount"])) > 1e-4
            notes = []
            if qty_diff:
                notes.append(f"QTY {a['qty']:g}->{b['qty']:g}")
            if rate_diff:
                notes.append(f"Rate Rs.{a['Net Unit Rate']:,.2f}->Rs.{b['Net Unit Rate']:,.2f}")
            if disc_diff:
                notes.append(f"Disc {a['discount']:g}%->{b['discount']:g}%")

            status = "Modified" if notes else "Unchanged"
            counts[status] += 1
            delta = float(b["Total Amnt"]) - float(a["Total Amnt"])
            rows.append(
                {
                    "Status": status,
                    "Main Material": b["main_material"],
                    "Sub Material": b["sub_material"],
                    "Old QTY": float(a["qty"]),
                    "New QTY": float(b["qty"]),
                    "Old Net Rate": round(float(a["Net Unit Rate"]), 2),
                    "New Net Rate": round(float(b["Net Unit Rate"]), 2),
                    "Old Total": round(float(a["Total Amnt"]), 2),
                    "New Total": round(float(b["Total Amnt"]), 2),
                    "Delta (INR)": round(delta, 2),
                    "Change Notes": "; ".join(notes) if notes else "No change",
                }
            )

    diff_df = pd.DataFrame(rows)
    basic_delta = sum_b["basic_total"] - sum_a["basic_total"]
    grand_delta = sum_b["grand_total_incl_gst"] - sum_a["grand_total_incl_gst"]
    pct_delta = (grand_delta / sum_a["grand_total_incl_gst"] * 100.0) if sum_a["grand_total_incl_gst"] > 0 else 0.0

    comp_meta = {
        "label_a": f"Annexure {rev_a['annexure_no']} (Rev {rev_a['revision']})",
        "label_b": f"Annexure {rev_b['annexure_no']} (Rev {rev_b['revision']})",
        "date_a": rev_a.get("created_at", ""),
        "date_b": rev_b.get("created_at", ""),
        "customer": rev_b.get("customer") or rev_a.get("customer", ""),
        "project": rev_b.get("project") or rev_a.get("project", ""),
        "company_name": rev_b.get("company_name") or rev_a.get("company_name", "Quotation Comparison"),
        "sum_a": sum_a,
        "sum_b": sum_b,
        "basic_delta": basic_delta,
        "grand_delta": grand_delta,
        "pct_delta": pct_delta,
        "counts": counts,
    }
    return diff_df, comp_meta


# ============================================================
# EXPORT 1: INTERNAL COSTING EXCEL (EXACT quotation 6500389 FORMAT)
# ============================================================
def build_internal_quotation_excel(
    final_df: pd.DataFrame,
    meta: dict,
    summary: dict,
    profit_pct: float,
    default_make: str,
    audit_df: pd.DataFrame = None,
) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    font_title = Font(name="Calibri", size=13, bold=True, color="1F4E78")
    font_cat = Font(name="Calibri", size=11, bold=True, color="000000")
    font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, color="000000")
    font_loss = Font(name="Calibri", size=10, bold=True, color="9C0006")
    font_total = Font(name="Calibri", size=11, bold=True, color="000000")

    fill_cat = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_profit = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_total = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_loss = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    thin = Side(style="thin", color="BFBFBF")
    med = Side(style="medium", color="1F4E78")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(top=med, bottom=med, left=thin, right=thin)

    annexure_label = f"Annexure {meta['annexure_no']} (Rev {meta['revision']})"
    ws.cell(row=1, column=2, value=annexure_label).font = font_title
    ws.row_dimensions[1].height = 24

    groups = list(final_df.groupby("main_material", sort=False)) if not final_df.empty else []
    current_row = 2
    first_data_row = None

    for g_idx, (cat_name, grp) in enumerate(groups):
        if g_idx == 0:
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=2)
            c_cat = ws.cell(row=current_row, column=1, value=cat_name)
            c_cat.font = font_cat
            c_cat.fill = fill_cat
            c_cat.alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(row=current_row, column=1).border = border_cell
            ws.cell(row=current_row, column=2).border = border_cell

            headers = {
                3: "Make",
                4: "QTY",
                5: "Amnt",
                6: "Discount",
                7: "Total Amnt",
                9: "Purchase",
                11: "Profit",
                13: "Net Purchase Cost",
                14: "Net Profit",
                15: "Margin Check",
            }
            for col_i, h_text in headers.items():
                c = ws.cell(row=current_row, column=col_i, value=h_text)
                c.font = font_hdr
                c.fill = fill_hdr
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = border_cell

            c_prof = ws.cell(row=current_row, column=12, value=float(profit_pct))
            c_prof.font = Font(name="Calibri", size=11, bold=True, color="9C6500")
            c_prof.fill = fill_profit
            c_prof.alignment = Alignment(horizontal="center", vertical="center")
            c_prof.border = border_cell
            ws.row_dimensions[current_row].height = 24
            current_row += 1
        else:
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=2)
            c_cat = ws.cell(row=current_row, column=1, value=cat_name)
            c_cat.font = font_cat
            c_cat.alignment = Alignment(horizontal="left", vertical="center")
            for col_i in range(1, 10):
                cell = ws.cell(row=current_row, column=col_i)
                cell.fill = fill_cat
                cell.border = border_cell
            ws.row_dimensions[current_row].height = 21
            current_row += 1

        for sr_no, (_, item) in enumerate(grp.iterrows(), start=1):
            if first_data_row is None:
                first_data_row = current_row
            r = current_row
            is_loss = item.get("Loss Alert") == "🔴 LOSS"

            ws.cell(row=r, column=1, value=sr_no).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r, column=2, value=item["sub_material"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.cell(row=r, column=3, value=default_make).alignment = Alignment(horizontal="center", vertical="center")

            c4 = ws.cell(row=r, column=4, value=float(item["qty"]))
            c4.number_format = "#,##0.##"
            c4.alignment = Alignment(horizontal="right", vertical="center")

            c5 = ws.cell(row=r, column=5, value=f"=I{r}*(1+$L$2/100)")
            c5.number_format = "#,##0.00"
            c5.alignment = Alignment(horizontal="right", vertical="center")

            c6 = ws.cell(row=r, column=6, value=float(item["discount"]))
            c6.number_format = "0.##"
            c6.alignment = Alignment(horizontal="right", vertical="center")

            c7 = ws.cell(row=r, column=7, value=f"=D{r}*E{r}*(1-F{r}/100)")
            c7.number_format = "#,##0.00"
            c7.alignment = Alignment(horizontal="right", vertical="center")

            c9 = ws.cell(row=r, column=9, value=float(item["purchase_price"]))
            c9.number_format = "#,##0.00"
            c9.alignment = Alignment(horizontal="right", vertical="center")

            # Actual Discounted Purchase Cost paid to vendor: QTY * Purchase * (1 - Discount/100)
            p_qty_val = float(item.get("purchase_qty", item["qty"]))
            c13_formula = f"=D{r}*I{r}*(1-F{r}/100)" if abs(p_qty_val - float(item["qty"])) < 1e-6 else f"={p_qty_val}*I{r}*(1-F{r}/100)"
            c13 = ws.cell(row=r, column=13, value=c13_formula)
            c13.number_format = "#,##0.00"
            c13.alignment = Alignment(horizontal="right", vertical="center")

            # True Net Profit = Total Amnt - Discounted Purchase Cost
            c14 = ws.cell(row=r, column=14, value=f"=G{r}-M{r}")
            c14.number_format = "#,##0.00"
            c14.alignment = Alignment(horizontal="right", vertical="center")

            c15 = ws.cell(row=r, column=15, value=f'=IF(I{r}=0,"ZERO RATE",IF(N{r}<0,"LOSS","OK"))')
            c15.alignment = Alignment(horizontal="center", vertical="center")

            for col_i in (1, 2, 3, 4, 5, 6, 7, 9, 13, 14, 15):
                cell = ws.cell(row=r, column=col_i)
                cell.font = font_loss if is_loss else font_data
                cell.border = border_cell
                if is_loss:
                    cell.fill = fill_loss

            current_row += 1

    last_data_row = current_row - 1
    total_row = current_row
    if first_data_row is not None:
        ws.cell(row=total_row, column=5, value="TOTAL").font = font_total
        ws.cell(row=total_row, column=5).alignment = Alignment(horizontal="right", vertical="center")
        c_tot = ws.cell(row=total_row, column=7, value=f"=SUM(G{first_data_row}:G{last_data_row})")
        c_tot.font = font_total
        c_tot.number_format = "#,##0.00"
        c_tot.alignment = Alignment(horizontal="right", vertical="center")

        c_tot_p = ws.cell(row=total_row, column=13, value=f"=SUM(M{first_data_row}:M{last_data_row})")
        c_tot_p.font = font_total
        c_tot_p.number_format = "#,##0.00"
        c_tot_p.alignment = Alignment(horizontal="right", vertical="center")

        c_tot_np = ws.cell(row=total_row, column=14, value=f"=SUM(N{first_data_row}:N{last_data_row})")
        c_tot_np.font = font_total
        c_tot_np.number_format = "#,##0.00"
        c_tot_np.alignment = Alignment(horizontal="right", vertical="center")

        for col_i in list(range(1, 10)) + [13, 14]:
            ws.cell(row=total_row, column=col_i).fill = fill_total
            ws.cell(row=total_row, column=col_i).border = border_total
        ws.row_dimensions[total_row].height = 24

    widths = {1: 10, 2: 68, 3: 12, 4: 10, 5: 13, 6: 11, 7: 16, 8: 3, 9: 13, 10: 3, 11: 10, 12: 8, 13: 18, 14: 15, 15: 14}
    for col_i, w in widths.items():
        ws.column_dimensions[get_column_letter(col_i)].width = w
    ws.freeze_panes = "A3"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws_sum = wb.create_sheet("Commercial_Summary")
    ws_sum.cell(row=1, column=1, value=f"{meta.get('company_name', 'QUOTATION')} — INTERNAL COMMERCIAL SUMMARY").font = font_title
    meta_rows = [
        ("Quotation / Annexure No", f"{meta['annexure_no']} (Rev {meta['revision']})"),
        ("Date", meta["quote_date"]),
        ("Customer", meta.get("customer", "")),
        ("Project", meta.get("project", "")),
        ("Location", meta.get("location", "")),
    ]
    r_s = 3
    for k, v in meta_rows:
        ws_sum.cell(row=r_s, column=1, value=k).font = font_cat
        ws_sum.cell(row=r_s, column=2, value=v).font = font_data
        r_s += 1

    r_s += 1
    ws_sum.cell(row=r_s, column=1, value="Commercial Component").font = font_hdr
    ws_sum.cell(row=r_s, column=1).fill = fill_hdr
    ws_sum.cell(row=r_s, column=2, value="Amount (INR)").font = font_hdr
    ws_sum.cell(row=r_s, column=2).fill = fill_hdr
    r_s += 1

    basic_ref = f"=Sheet1!G{total_row}" if first_data_row is not None else 0
    net_purch_ref = f"=Sheet1!M{total_row}" if first_data_row is not None else 0

    r_basic = r_s
    ws_sum.cell(row=r_basic, column=1, value="Basic Material Total (Ex-Works)").font = font_data
    ws_sum.cell(row=r_basic, column=2, value=basic_ref).number_format = "#,##0.00"

    r_pf = r_basic + 1
    ws_sum.cell(row=r_pf, column=1, value=f"Packing & Forwarding ({summary['pf_pct']:g}%)").font = font_data
    ws_sum.cell(row=r_pf, column=2, value=f"=B{r_basic}*{summary['pf_pct']/100.0}").number_format = "#,##0.00"

    r_tax = r_pf + 1
    ws_sum.cell(row=r_tax, column=1, value="Taxable Value").font = font_cat
    ws_sum.cell(row=r_tax, column=2, value=f"=B{r_basic}+B{r_pf}").number_format = "#,##0.00"

    r_gst = r_tax + 1
    ws_sum.cell(row=r_gst, column=1, value=f"GST ({summary['gst_pct']:g}%)").font = font_data
    ws_sum.cell(row=r_gst, column=2, value=f"=B{r_tax}*{summary['gst_pct']/100.0}").number_format = "#,##0.00"

    r_gt = r_gst + 1
    ws_sum.cell(row=r_gt, column=1, value="GRAND TOTAL (Inclusive of GST)").font = font_total
    c_gt = ws_sum.cell(row=r_gt, column=2, value=f"=B{r_tax}+B{r_gst}")
    c_gt.font = font_total
    c_gt.number_format = "#,##0.00"
    ws_sum.cell(row=r_gt, column=1).fill = fill_total
    ws_sum.cell(row=r_gt, column=2).fill = fill_total

    r_int = r_gt + 2
    ws_sum.cell(row=r_int, column=1, value="Actual Net Purchase Cost (After Vendor Discount)").font = font_cat
    ws_sum.cell(row=r_int, column=2, value=net_purch_ref).number_format = "#,##0.00"
    ws_sum.cell(row=r_int + 1, column=1, value="Net Profit (Basic Total - Net Purchase Cost)").font = font_cat
    ws_sum.cell(row=r_int + 1, column=2, value=f"=B{r_basic}-B{r_int}").number_format = "#,##0.00"
    ws_sum.cell(row=r_int + 2, column=1, value="Overall Margin % (on Net Purchase Cost)").font = font_cat
    c_mp = ws_sum.cell(row=r_int + 2, column=2, value=f"=IF(B{r_int}>0, (B{r_int+1}/B{r_int})*100, 0)")
    c_mp.number_format = '0.00"%"'

    ws_sum.column_dimensions["A"].width = 46
    ws_sum.column_dimensions["B"].width = 44

    if audit_df is not None and not audit_df.empty:
        ws2 = wb.create_sheet("Match_Audit")
        for c_idx, col_name in enumerate(audit_df.columns, start=1):
            c = ws2.cell(row=1, column=c_idx, value=col_name)
            c.font = font_hdr
            c.fill = fill_hdr
            c.alignment = Alignment(horizontal="center")
        for r_idx, (_, row) in enumerate(audit_df.iterrows(), start=2):
            for c_idx, val in enumerate(row.tolist(), start=1):
                cell = ws2.cell(row=r_idx, column=c_idx, value=val)
                cell.font = font_data
                cell.border = border_cell
        for col_i in range(1, len(audit_df.columns) + 1):
            ws2.column_dimensions[get_column_letter(col_i)].width = 34
        ws2.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ============================================================
# EXPORT 2: CUSTOMER-FACING EXCEL (WITH LOGO & NO COSTING)
# ============================================================
def build_customer_quotation_excel(
    final_df: pd.DataFrame,
    meta: dict,
    summary: dict,
    default_make: str,
    logo_bytes: bytes = None,
) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws_cov = wb.active
    ws_cov.title = "Quotation_Cover"

    font_company = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_cat = Font(name="Calibri", size=11, bold=True, color="000000")
    font_data = Font(name="Calibri", size=10, color="000000")
    font_total = Font(name="Calibri", size=11, bold=True, color="000000")

    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_cat = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_total = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_light = PatternFill(start_color="F2F6FC", end_color="F2F6FC", fill_type="solid")

    thin = Side(style="thin", color="BFBFBF")
    med = Side(style="medium", color="1F4E78")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(top=med, bottom=med, left=thin, right=thin)

    logo_added = False
    if logo_bytes and HAS_PIL:
        try:
            pil_im = PILImage.open(io.BytesIO(logo_bytes))
            aspect = pil_im.width / float(pil_im.height or 1)
            xl_img = XLImage(io.BytesIO(logo_bytes))
            xl_img.height = 54
            xl_img.width = min(210, int(54 * aspect))
            ws_cov.add_image(xl_img, "A1")
            ws_cov.row_dimensions[1].height = 48
            ws_cov.merge_cells("B1:D1")
            c_banner = ws_cov.cell(row=1, column=2, value=f"{meta.get('company_name', 'SUNDRY ITEMS QUOTATION').upper()} — COMMERCIAL OFFER")
            c_banner.font = font_company
            c_banner.fill = fill_hdr
            c_banner.alignment = Alignment(horizontal="center", vertical="center")
            logo_added = True
        except Exception:
            logo_added = False

    if not logo_added:
        ws_cov.merge_cells("A1:D1")
        c_banner = ws_cov.cell(row=1, column=1, value=f"{meta.get('company_name', 'SUNDRY ITEMS QUOTATION').upper()} — COMMERCIAL OFFER")
        c_banner.font = font_company
        c_banner.fill = fill_hdr
        c_banner.alignment = Alignment(horizontal="center", vertical="center")
        ws_cov.row_dimensions[1].height = 36

    details = [
        ("Quotation / Ref No:", f"QTN-{meta['annexure_no']}-Rev{meta['revision']}", "Date:", meta["quote_date"]),
        ("Customer Name:", meta.get("customer", "-"), "Location:", meta.get("location", "-")),
        ("Project Name:", meta.get("project", "-"), "Subject:", "Supply of Sundry Electrical Materials"),
    ]
    for idx, (k1, v1, k2, v2) in enumerate(details, start=3):
        ws_cov.cell(row=idx, column=1, value=k1).font = font_cat
        ws_cov.cell(row=idx, column=2, value=v1).font = font_data
        ws_cov.cell(row=idx, column=3, value=k2).font = font_cat
        ws_cov.cell(row=idx, column=4, value=v2).font = font_data
        for c_i in range(1, 5):
            ws_cov.cell(row=idx, column=c_i).border = border_cell
            if c_i in (1, 3):
                ws_cov.cell(row=idx, column=c_i).fill = fill_light

    ws_ps = wb.create_sheet("Price_Schedule")
    ws_ps.merge_cells("A1:G1")
    c_ps_t = ws_ps.cell(row=1, column=1, value=f"PRICE SCHEDULE — ANNEXURE {meta['annexure_no']} (Rev {meta['revision']})")
    c_ps_t.font = font_sub
    c_ps_t.alignment = Alignment(horizontal="left", vertical="center")
    ws_ps.row_dimensions[1].height = 24

    ps_headers = ["Sr.No", "Material Description", "Make", "QTY", "Unit Rate (INR)", "Discount (%)", "Total Amount (INR)"]
    for c_i, h in enumerate(ps_headers, start=1):
        c = ws_ps.cell(row=2, column=c_i, value=h)
        c.font = font_hdr
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws_ps.row_dimensions[2].height = 24

    current_row = 3
    first_data_row = None
    for cat_name, grp in final_df.groupby("main_material", sort=False):
        ws_ps.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=7)
        c_cat = ws_ps.cell(row=current_row, column=1, value=cat_name)
        c_cat.font = font_cat
        c_cat.alignment = Alignment(horizontal="left", vertical="center")
        for c_i in range(1, 8):
            ws_ps.cell(row=current_row, column=c_i).fill = fill_cat
            ws_ps.cell(row=current_row, column=c_i).border = border_cell
        ws_ps.row_dimensions[current_row].height = 20
        current_row += 1

        for sr_no, (_, item) in enumerate(grp.iterrows(), start=1):
            if first_data_row is None:
                first_data_row = current_row
            r = current_row
            ws_ps.cell(row=r, column=1, value=sr_no).alignment = Alignment(horizontal="center", vertical="center")
            ws_ps.cell(row=r, column=2, value=item["sub_material"]).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws_ps.cell(row=r, column=3, value=default_make).alignment = Alignment(horizontal="center", vertical="center")

            c4 = ws_ps.cell(row=r, column=4, value=float(item["qty"]))
            c4.number_format = "#,##0.##"
            c4.alignment = Alignment(horizontal="right", vertical="center")

            c5 = ws_ps.cell(row=r, column=5, value=round(float(item["Amnt"]), 2))
            c5.number_format = "#,##0.00"
            c5.alignment = Alignment(horizontal="right", vertical="center")

            c6 = ws_ps.cell(row=r, column=6, value=float(item["discount"]))
            c6.number_format = "0.##"
            c6.alignment = Alignment(horizontal="right", vertical="center")

            c7 = ws_ps.cell(row=r, column=7, value=f"=D{r}*E{r}*(1-F{r}/100)")
            c7.number_format = "#,##0.00"
            c7.alignment = Alignment(horizontal="right", vertical="center")

            for c_i in range(1, 8):
                ws_ps.cell(row=r, column=c_i).font = font_data
                ws_ps.cell(row=r, column=c_i).border = border_cell
            current_row += 1

    last_data_row = current_row - 1
    ps_total_row = current_row
    ws_ps.cell(row=ps_total_row, column=6, value="SUBTOTAL").font = font_total
    ws_ps.cell(row=ps_total_row, column=6).alignment = Alignment(horizontal="right")
    c_sub = ws_ps.cell(row=ps_total_row, column=7, value=f"=SUM(G{first_data_row}:G{last_data_row})" if first_data_row else 0)
    c_sub.font = font_total
    c_sub.number_format = "#,##0.00"
    for c_i in range(1, 8):
        ws_ps.cell(row=ps_total_row, column=c_i).fill = fill_total
        ws_ps.cell(row=ps_total_row, column=c_i).border = border_total

    for col_i, w in {1: 8, 2: 64, 3: 12, 4: 10, 5: 15, 6: 13, 7: 18}.items():
        ws_ps.column_dimensions[get_column_letter(col_i)].width = w
    ws_ps.freeze_panes = "A3"
    ws_ps.page_setup.orientation = ws_ps.ORIENTATION_LANDSCAPE
    ws_ps.page_setup.fitToWidth = 1
    ws_ps.page_setup.fitToHeight = 0
    ws_ps.sheet_properties.pageSetUpPr.fitToPage = True

    r_c = 8
    ws_cov.merge_cells(start_row=r_c, start_column=1, end_row=r_c, end_column=3)
    ws_cov.cell(row=r_c, column=1, value="COMMERCIAL SUMMARY").font = font_hdr
    ws_cov.cell(row=r_c, column=4, value="AMOUNT (INR)").font = font_hdr
    for c_i in range(1, 5):
        ws_cov.cell(row=r_c, column=c_i).fill = fill_hdr
        ws_cov.cell(row=r_c, column=c_i).alignment = Alignment(horizontal="center")
        ws_cov.cell(row=r_c, column=c_i).border = border_cell

    summary_lines = [
        ("Basic Price of Sundry Items (as per Price_Schedule)", f"=Price_Schedule!G{ps_total_row}", False),
        (f"Packing & Forwarding Charges ({summary['pf_pct']:g}%)", f"=D9*{summary['pf_pct']/100.0}", False),
        ("Sub-Total (Taxable Value)", "=D9+D10", True),
        (f"GST @ {summary['gst_pct']:g}%", f"=D11*{summary['gst_pct']/100.0}", False),
        ("GRAND TOTAL (Inclusive of GST)", "=D11+D12", True),
    ]
    for offset, (lbl, formula, bold_flag) in enumerate(summary_lines, start=1):
        rr = r_c + offset
        ws_cov.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
        ws_cov.cell(row=rr, column=1, value=lbl).font = font_total if bold_flag else font_data
        c_val = ws_cov.cell(row=rr, column=4, value=formula)
        c_val.font = font_total if bold_flag else font_data
        c_val.number_format = "#,##0.00"
        c_val.alignment = Alignment(horizontal="right")
        for c_i in range(1, 5):
            ws_cov.cell(row=rr, column=c_i).border = border_total if offset == 5 else border_cell
            if offset == 5:
                ws_cov.cell(row=rr, column=c_i).fill = fill_total

    r_t = 16
    ws_cov.merge_cells(start_row=r_t, start_column=1, end_row=r_t, end_column=4)
    ws_cov.cell(row=r_t, column=1, value="TERMS & CONDITIONS").font = font_sub
    for line in str(meta.get("terms", DEFAULT_TERMS)).splitlines():
        if line.strip():
            r_t += 1
            ws_cov.merge_cells(start_row=r_t, start_column=1, end_row=r_t, end_column=4)
            ws_cov.cell(row=r_t, column=1, value=line.strip()).font = font_data

    for col_i, w in {1: 28, 2: 38, 3: 18, 4: 24}.items():
        ws_cov.column_dimensions[get_column_letter(col_i)].width = w
    ws_cov.page_setup.fitToWidth = 1
    ws_cov.page_setup.fitToHeight = 1
    ws_cov.sheet_properties.pageSetUpPr.fitToPage = True

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ============================================================
# EXPORT 3: CUSTOMER-FACING PDF (ZERO-OVERLAP WRAPPED ROWS)
# ============================================================
def safe_pdf_text(text: str) -> str:
    return str(text).replace("₹", "Rs.").encode("latin-1", "replace").decode("latin-1")


def _pdf_cell(pdf: FPDF, w: float, h: float, txt: str = "", border=0, align: str = "L", fill: bool = False, new_line: bool = False):
    if new_line:
        if IS_FPDF2:
            pdf.cell(w, h, txt, border=border, align=align, fill=fill, new_x="LMARGIN", new_y="NEXT")
        else:
            pdf.cell(w, h, txt, border=border, align=align, fill=fill, ln=1)
    else:
        pdf.cell(w, h, txt, border=border, align=align, fill=fill)


def _pdf_multi_line(pdf: FPDF, h: float, txt: str):
    pdf.set_x(pdf.l_margin)
    usable_w = pdf.w - pdf.l_margin - pdf.r_margin
    if IS_FPDF2:
        pdf.multi_cell(usable_w, h, txt, new_x="LMARGIN", new_y="NEXT")
    else:
        pdf.multi_cell(usable_w, h, txt)
    pdf.set_x(pdf.l_margin)


def _wrap_text_to_width(pdf: FPDF, text: str, max_w: float) -> list:
    """Word-wraps text strictly within max_w mm so it NEVER overflows into adjacent columns."""
    text = safe_pdf_text(text).strip()
    if not text:
        return [""]
    words = text.split()
    lines = []
    cur = ""
    for word in words:
        if pdf.get_string_width(word) > max_w:
            if cur:
                lines.append(cur)
                cur = ""
            chunk = ""
            for ch in word:
                if pdf.get_string_width(chunk + ch) <= max_w:
                    chunk += ch
                else:
                    if chunk:
                        lines.append(chunk)
                    chunk = ch
            cur = chunk
            continue
        test = f"{cur} {word}".strip()
        if pdf.get_string_width(test) <= max_w:
            cur = test
        else:
            if cur:
                lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines or [""]


def _draw_wrapped_table_row(pdf: FPDF, widths: list, values: list, aligns: list, line_h: float = 4.0, min_h: float = 6.2, fill: bool = False, on_page_break=None):
    """Draws a multi-line bordered row with vertical centering and automatic header repeat on page breaks."""
    wrapped_cols = [_wrap_text_to_width(pdf, val, max(4.0, w - 2.6)) for val, w in zip(values, widths)]
    max_lines = max(len(c) for c in wrapped_cols)
    row_h = max(min_h, max_lines * line_h + 2.0)

    if pdf.get_y() + row_h > pdf.page_break_trigger:
        pdf.add_page()
        if on_page_break:
            on_page_break()

    x_start = pdf.l_margin
    y_start = pdf.get_y()
    cur_x = x_start

    for w, lines, al in zip(widths, wrapped_cols, aligns):
        pdf.rect(cur_x, y_start, w, row_h, style="DF" if fill else "D")
        block_h = len(lines) * line_h
        y_text = y_start + (row_h - block_h) / 2.0
        for ln_idx, line_txt in enumerate(lines):
            pdf.set_xy(cur_x + 1.3, y_text + ln_idx * line_h)
            _pdf_cell(pdf, w - 2.6, line_h, line_txt, border=0, align=al, fill=False, new_line=False)
        cur_x += w

    pdf.set_xy(x_start, y_start + row_h)


def _pdf_add_logo_header(pdf: FPDF, title_text: str, logo_bytes: bytes = None):
    if logo_bytes:
        tmp_path = None
        try:
            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
                tf.write(logo_bytes)
                tmp_path = tf.name
            pdf.image(tmp_path, x=10, y=10, h=14)
            pdf.set_xy(54, 10)
            pdf.set_fill_color(31, 78, 120)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font("Helvetica", "B", 12)
            _pdf_cell(pdf, 0, 14, safe_pdf_text(title_text), align="C", fill=True, new_line=True)
            pdf.ln(3)
            pdf.set_x(pdf.l_margin)
            return
        except Exception:
            pass
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except Exception:
                    pass

    pdf.set_x(pdf.l_margin)
    pdf.set_fill_color(31, 78, 120)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 13)
    _pdf_cell(pdf, 0, 12, safe_pdf_text(title_text), align="C", fill=True, new_line=True)
    pdf.ln(3)
    pdf.set_x(pdf.l_margin)


def build_customer_pdf(final_df: pd.DataFrame, meta: dict, summary: dict, default_make: str, logo_bytes: bytes = None) -> io.BytesIO:
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    _pdf_add_logo_header(pdf, f"{meta.get('company_name', 'COMMERCIAL QUOTATION')} - QUOTATION", logo_bytes=logo_bytes)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "B", 9)
    _pdf_cell(pdf, 32, 6, "Quotation Ref:", border=1)
    pdf.set_font("Helvetica", "", 9)
    _pdf_cell(pdf, 68, 6, safe_pdf_text(f"QTN-{meta['annexure_no']}-Rev{meta['revision']}"), border=1)
    pdf.set_font("Helvetica", "B", 9)
    _pdf_cell(pdf, 25, 6, "Date:", border=1)
    pdf.set_font("Helvetica", "", 9)
    _pdf_cell(pdf, 0, 6, safe_pdf_text(meta["quote_date"]), border=1, new_line=True)

    pdf.set_font("Helvetica", "B", 9)
    _pdf_cell(pdf, 32, 6, "Customer:", border=1)
    pdf.set_font("Helvetica", "", 9)
    _pdf_cell(pdf, 68, 6, safe_pdf_text(meta.get("customer", "-")[:40]), border=1)
    pdf.set_font("Helvetica", "B", 9)
    _pdf_cell(pdf, 25, 6, "Location:", border=1)
    pdf.set_font("Helvetica", "", 9)
    _pdf_cell(pdf, 0, 6, safe_pdf_text(meta.get("location", "-")[:30]), border=1, new_line=True)

    pdf.set_font("Helvetica", "B", 9)
    _pdf_cell(pdf, 32, 6, "Project:", border=1)
    pdf.set_font("Helvetica", "", 9)
    _pdf_cell(pdf, 0, 6, safe_pdf_text(meta.get("project", "-")[:95]), border=1, new_line=True)
    pdf.ln(4)

    widths = [10, 86, 18, 14, 20, 14, 28]
    headers = ["Sr", "Material Description", "Make", "QTY", "Rate (Rs)", "Disc%", "Total (Rs)"]
    aligns = ["C", "L", "C", "R", "R", "R", "R"]

    def draw_table_header():
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(31, 78, 120)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 8)
        for w, h in zip(widths, headers):
            _pdf_cell(pdf, w, 7, h, border=1, align="C", fill=True)
        pdf.ln()
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "", 7.5)

    draw_table_header()

    for cat_name, grp in final_df.groupby("main_material", sort=False):
        if pdf.get_y() + 12 > pdf.page_break_trigger:
            pdf.add_page()
            draw_table_header()
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(217, 225, 242)
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "B", 8)
        _pdf_cell(pdf, sum(widths), 6.2, safe_pdf_text(cat_name), border=1, fill=True, new_line=True)

        pdf.set_font("Helvetica", "", 7.5)
        for sr_no, (_, item) in enumerate(grp.iterrows(), start=1):
            row_vals = [
                str(sr_no),
                str(item["sub_material"]),
                str(default_make),
                f"{item['qty']:g}",
                f"{item['Amnt']:,.2f}",
                f"{item['discount']:g}",
                f"{item['Total Amnt']:,.2f}",
            ]
            _draw_wrapped_table_row(
                pdf,
                widths=widths,
                values=row_vals,
                aligns=aligns,
                line_h=4.0,
                min_h=6.2,
                fill=False,
                on_page_break=draw_table_header,
            )

    if pdf.get_y() + 42 > pdf.page_break_trigger:
        pdf.add_page()
    pdf.ln(3)
    sum_rows = [
        ("Basic Material Total", f"Rs. {summary['basic_total']:,.2f}", False),
        (f"Packing & Forwarding ({summary['pf_pct']:g}%)", f"Rs. {summary['pf_amount']:,.2f}", False),
        ("Taxable Value", f"Rs. {summary['taxable_total']:,.2f}", True),
        (f"GST ({summary['gst_pct']:g}%)", f"Rs. {summary['gst_amount']:,.2f}", False),
        ("GRAND TOTAL (Inclusive of GST)", f"Rs. {summary['grand_total_incl_gst']:,.2f}", True),
    ]
    for idx_s, (lbl, val, is_bold) in enumerate(sum_rows):
        pdf.set_x(pdf.l_margin)
        pdf.set_font("Helvetica", "B" if is_bold else "", 9)
        if idx_s == 4:
            pdf.set_fill_color(226, 239, 218)
        _pdf_cell(pdf, 130, 6.5, safe_pdf_text(lbl), border=1, align="R", fill=(idx_s == 4))
        _pdf_cell(pdf, 60, 6.5, safe_pdf_text(val), border=1, align="R", fill=(idx_s == 4), new_line=True)

    pdf.ln(4)
    pdf.set_x(pdf.l_margin)
    pdf.set_font("Helvetica", "B", 9)
    _pdf_cell(pdf, 0, 6, "Terms & Conditions:", new_line=True)
    pdf.set_font("Helvetica", "", 8)
    for line in str(meta.get("terms", DEFAULT_TERMS)).splitlines():
        if line.strip():
            _pdf_multi_line(pdf, 4.5, safe_pdf_text(line.strip()))

    raw_pdf = pdf.output() if IS_FPDF2 else pdf.output(dest="S")
    pdf_bytes = raw_pdf.encode("latin-1") if isinstance(raw_pdf, str) else bytes(raw_pdf)
    buf = io.BytesIO(pdf_bytes)
    buf.seek(0)
    return buf


# ============================================================
# EXPORT 4 & 5: REVISION COMPARISON EXCEL & PDF (WRAPPED, NO OVERLAP)
# ============================================================
def build_comparison_excel(diff_df: pd.DataFrame, comp_meta: dict) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Revision_Comparison"

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="000000")
    font_data = Font(name="Calibri", size=10, color="000000")

    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_add = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_rem = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    fill_mod = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    thin = Side(style="thin", color="BFBFBF")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:K1")
    c_t = ws.cell(row=1, column=1, value=f"QUOTATION REVISION COMPARISON: {comp_meta['label_a']}  vs  {comp_meta['label_b']}")
    c_t.font = font_title
    c_t.fill = fill_hdr
    c_t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    sum_rows = [
        ("Customer", comp_meta["customer"], "Baseline Basic Total (INR)", comp_meta["sum_a"]["basic_total"]),
        ("Project", comp_meta["project"], "Revised Basic Total (INR)", comp_meta["sum_b"]["basic_total"]),
        ("Baseline Date", comp_meta["date_a"], "Baseline Grand Total Incl. GST", comp_meta["sum_a"]["grand_total_incl_gst"]),
        ("Revised Date", comp_meta["date_b"], "Revised Grand Total Incl. GST", comp_meta["sum_b"]["grand_total_incl_gst"]),
        (
            "Changes Summary",
            f"Added: {comp_meta['counts']['Added']} | Removed: {comp_meta['counts']['Removed']} | Modified: {comp_meta['counts']['Modified']}",
            "Net Variance (INR / %)",
            f"Rs. {comp_meta['grand_delta']:+,.2f} ({comp_meta['pct_delta']:+.1f}%)",
        ),
    ]
    for r_i, (k1, v1, k2, v2) in enumerate(sum_rows, start=3):
        ws.cell(row=r_i, column=1, value=k1).font = font_bold
        ws.merge_cells(start_row=r_i, start_column=2, end_row=r_i, end_column=6)
        ws.cell(row=r_i, column=2, value=v1).font = font_data
        ws.merge_cells(start_row=r_i, start_column=7, end_row=r_i, end_column=9)
        ws.cell(row=r_i, column=7, value=k2).font = font_bold
        ws.merge_cells(start_row=r_i, start_column=10, end_row=r_i, end_column=11)
        c_v2 = ws.cell(row=r_i, column=10, value=v2)
        c_v2.font = font_bold
        if isinstance(v2, (int, float)):
            c_v2.number_format = "#,##0.00"
            c_v2.alignment = Alignment(horizontal="right")

    hdr_row = 9
    cols = list(diff_df.columns)
    for c_i, col_name in enumerate(cols, start=1):
        c = ws.cell(row=hdr_row, column=c_i, value=col_name)
        c.font = font_hdr
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell
    ws.row_dimensions[hdr_row].height = 24

    for idx, (_, row) in enumerate(diff_df.iterrows(), start=hdr_row + 1):
        st_val = row["Status"]
        row_fill = fill_add if st_val == "Added" else (fill_rem if st_val == "Removed" else (fill_mod if st_val == "Modified" else None))
        for c_i, col_name in enumerate(cols, start=1):
            val = row[col_name]
            cell = ws.cell(row=idx, column=c_i, value=val)
            cell.font = font_bold if col_name in ("Status", "Delta (INR)") else font_data
            cell.border = border_cell
            if row_fill is not None:
                cell.fill = row_fill
            if col_name in ("Old Net Rate", "New Net Rate", "Old Total", "New Total", "Delta (INR)"):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in ("Old QTY", "New QTY"):
                cell.number_format = "#,##0.##"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name == "Status":
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    widths = {1: 12, 2: 26, 3: 46, 4: 10, 5: 10, 6: 13, 7: 13, 8: 14, 9: 14, 10: 14, 11: 32}
    for c_i, w in widths.items():
        ws.column_dimensions[get_column_letter(c_i)].width = w
    ws.freeze_panes = "A10"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def build_comparison_pdf(diff_df: pd.DataFrame, comp_meta: dict, logo_bytes: bytes = None) -> io.BytesIO:
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    _pdf_add_logo_header(
        pdf,
        f"REVISION COMPARISON: {comp_meta['label_a']} vs {comp_meta['label_b']}",
        logo_bytes=logo_bytes,
    )

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "B", 8.5)
    _pdf_cell(pdf, 135, 6, safe_pdf_text(f"Customer: {comp_meta['customer']} | Project: {comp_meta['project'][:50]}"), border=1)
    _pdf_cell(
        pdf,
        0,
        6,
        safe_pdf_text(
            f"Grand Total Delta: Rs. {comp_meta['grand_delta']:+,.2f} ({comp_meta['pct_delta']:+.1f}%) | "
            f"+{comp_meta['counts']['Added']} Add / -{comp_meta['counts']['Removed']} Rem / {comp_meta['counts']['Modified']} Mod"
        ),
        border=1,
        new_line=True,
    )
    pdf.ln(3)

    widths = [18, 92, 16, 16, 24, 24, 24, 24, 39]
    headers = ["Status", "Sub Material", "Old Q", "New Q", "Old Rate", "New Rate", "Old Total", "New Total", "Delta / Notes"]
    aligns = ["C", "L", "R", "R", "R", "R", "R", "R", "L"]

    def draw_comp_header():
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(31, 78, 120)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 7.5)
        for w, h in zip(widths, headers):
            _pdf_cell(pdf, w, 7, h, border=1, align="C", fill=True)
        pdf.ln()
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "", 7)

    draw_comp_header()

    for _, r in diff_df.iterrows():
        st_val = r["Status"]
        if st_val == "Added":
            pdf.set_fill_color(226, 239, 218)
            fill = True
        elif st_val == "Removed":
            pdf.set_fill_color(255, 199, 206)
            fill = True
        elif st_val == "Modified":
            pdf.set_fill_color(255, 242, 204)
            fill = True
        else:
            fill = False

        row_vals = [
            st_val,
            str(r["Sub Material"]),
            f"{r['Old QTY']:g}",
            f"{r['New QTY']:g}",
            f"{r['Old Net Rate']:,.2f}",
            f"{r['New Net Rate']:,.2f}",
            f"{r['Old Total']:,.2f}",
            f"{r['New Total']:,.2f}",
            f"{r['Delta (INR)']:+,.0f} | {r['Change Notes']}",
        ]
        _draw_wrapped_table_row(
            pdf,
            widths=widths,
            values=row_vals,
            aligns=aligns,
            line_h=3.8,
            min_h=5.8,
            fill=fill,
            on_page_break=draw_comp_header,
        )

    raw_pdf = pdf.output() if IS_FPDF2 else pdf.output(dest="S")
    pdf_bytes = raw_pdf.encode("latin-1") if isinstance(raw_pdf, str) else bytes(raw_pdf)
    buf = io.BytesIO(pdf_bytes)
    buf.seek(0)
    return buf


# ============================================================
# 📉 QUOTED VS. ACTUAL PURCHASE VARIANCE AUDITOR ENGINE
# ============================================================
def parse_supplier_invoice_file(uploaded_file) -> pd.DataFrame:
    """Reads a supplier bill/invoice (.xlsx/.xlsm/.xls/.csv) into standard actuals columns."""
    fname = uploaded_file.name
    ext = os.path.splitext(fname)[1].lower()
    raw = uploaded_file.getvalue()
    df_raw = None

    if ext in (".xlsx", ".xlsm", ".xls"):
        eng = "xlrd" if ext == ".xls" else "openpyxl"
        df_raw = pd.read_excel(io.BytesIO(raw), header=None, engine=eng)
    elif ext in (".csv", ".tsv", ".txt"):
        for enc in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                df_raw = pd.read_csv(io.BytesIO(raw), header=None, encoding=enc, sep=None, engine="python", on_bad_lines="skip")
                break
            except Exception:
                continue

    if df_raw is None or df_raw.empty:
        return pd.DataFrame(columns=["sub_material", "actual_qty", "actual_net_unit_rate", "vendor_name", "invoice_no"])

    header_idx, cmap = None, {}
    for idx, row in df_raw.iterrows():
        vals = [str(v).strip().lower() for v in row.tolist()]
        d_col = next((i for i, v in enumerate(vals) if any(k in v for k in ["description", "sub_material", "sub material", "item", "particular", "material"])), None)
        r_col = next((i for i, v in enumerate(vals) if any(k in v for k in ["net rate", "actual rate", "unit rate", "rate", "price", "cost"])), None)
        t_col = next((i for i, v in enumerate(vals) if any(k in v for k in ["amount", "total", "value"])), None)
        if d_col is not None and (r_col is not None or t_col is not None):
            header_idx = idx
            q_col = next((i for i, v in enumerate(vals) if any(k in v for k in ["qty", "quantity", "nos"])), None)
            disc_col = next((i for i, v in enumerate(vals) if "disc" in v), None)
            v_col = next((i for i, v in enumerate(vals) if any(k in v for k in ["vendor", "supplier", "party"])), None)
            inv_col = next((i for i, v in enumerate(vals) if any(k in v for k in ["invoice", "bill", "inv no"])), None)
            cmap = {"desc": d_col, "qty": q_col, "rate": r_col, "total": t_col, "disc": disc_col, "vendor": v_col, "inv": inv_col}
            break

    if header_idx is None:
        return pd.DataFrame(columns=["sub_material", "actual_qty", "actual_net_unit_rate", "vendor_name", "invoice_no"])

    out = []
    for idx in range(header_idx + 1, len(df_raw)):
        row = df_raw.iloc[idx]
        desc = "" if pd.isna(row.iloc[cmap["desc"]]) else str(row.iloc[cmap["desc"]]).strip()
        if not desc or desc.upper() in ("TOTAL", "GRAND TOTAL", "SUBTOTAL"):
            continue
        qty = extract_qty(row.iloc[cmap["qty"]]) if cmap["qty"] is not None else 1.0
        rate = extract_qty(row.iloc[cmap["rate"]]) if cmap["rate"] is not None else 0.0
        disc = extract_qty(row.iloc[cmap["disc"]]) if cmap["disc"] is not None else 0.0
        tot = extract_qty(row.iloc[cmap["total"]]) if cmap["total"] is not None else 0.0

        if rate > 0 and disc > 0:
            net_unit = rate * (1.0 - disc / 100.0)
        elif rate > 0:
            net_unit = rate
        elif tot > 0 and qty > 0:
            net_unit = tot / qty
        else:
            net_unit = 0.0

        vendor = "" if (cmap["vendor"] is None or pd.isna(row.iloc[cmap["vendor"]])) else str(row.iloc[cmap["vendor"]]).strip()
        inv_no = "" if (cmap["inv"] is None or pd.isna(row.iloc[cmap["inv"]])) else str(row.iloc[cmap["inv"]]).strip()
        out.append({
            "sub_material": desc,
            "actual_qty": qty if qty > 0 else 1.0,
            "actual_net_unit_rate": round(net_unit, 4),
            "vendor_name": vendor,
            "invoice_no": inv_no or fname,
        })
    return pd.DataFrame(out)


def compute_purchase_variance(quoted_calc_df: pd.DataFrame, actual_df: pd.DataFrame, basic_quoted_total: float):
    rows = []
    for idx, r in quoted_calc_df.iterrows():
        q_qty = float(r.get("purchase_qty", r.get("qty", 0.0)))
        est_unit = float(r.get("Net Purchase Unit", 0.0))
        est_total = float(r.get("Total Purchase", q_qty * est_unit))
        sell_total = float(r.get("Total Amnt", 0.0))

        act_row = actual_df.iloc[idx]
        act_qty = float(pd.to_numeric(act_row.get("actual_qty", q_qty), errors="coerce") or 0.0)
        act_unit = float(pd.to_numeric(act_row.get("actual_net_unit_rate", est_unit), errors="coerce") or 0.0)
        act_total = act_qty * act_unit

        cost_var = act_total - est_total
        var_pct = (cost_var / est_total * 100.0) if est_total > 0 else 0.0
        est_profit = sell_total - est_total
        real_profit = sell_total - act_total
        status = "⚪ On Budget" if abs(cost_var) < 1e-2 else ("🟢 Saved" if cost_var < 0 else "🔴 Overrun")

        rows.append({
            "Status": status,
            "Main Material": r["main_material"],
            "Sub Material": r["sub_material"],
            "Est. QTY": q_qty,
            "Actual QTY": act_qty,
            "Est. Net Unit ₹": round(est_unit, 2),
            "Actual Paid Unit ₹": round(act_unit, 2),
            "Est. Purchase ₹": round(est_total, 2),
            "Actual Paid ₹": round(act_total, 2),
            "Cost Variance ₹": round(cost_var, 2),
            "Variance %": round(var_pct, 1),
            "Est. Profit ₹": round(est_profit, 2),
            "Realized Profit ₹": round(real_profit, 2),
            "Vendor": str(act_row.get("vendor_name", "")),
            "Invoice No": str(act_row.get("invoice_no", "")),
        })

    var_df = pd.DataFrame(rows)
    tot_est = float(var_df["Est. Purchase ₹"].sum())
    tot_act = float(var_df["Actual Paid ₹"].sum())
    real_profit = basic_quoted_total - tot_act
    return var_df, {
        "basic_quoted_total": basic_quoted_total,
        "tot_est_purchase": tot_est,
        "tot_actual_paid": tot_act,
        "tot_cost_variance": tot_act - tot_est,
        "est_profit": basic_quoted_total - tot_est,
        "realized_profit": real_profit,
        "realized_margin_pct": (real_profit / tot_act * 100.0) if tot_act > 0 else 0.0,
        "overrun_items": int((var_df["Status"] == "🔴 Overrun").sum()),
        "saved_items": int((var_df["Status"] == "🟢 Saved").sum()),
    }


def build_variance_excel(var_df: pd.DataFrame, v_sum: dict, quote_label: str) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Purchase_Variance_Audit"
    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="000000")
    font_data = Font(name="Calibri", size=10, color="000000")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_green = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    thin = Side(style="thin", color="BFBFBF")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:O1")
    c_t = ws.cell(row=1, column=1, value=f"QUOTED VS. ACTUAL PURCHASE VARIANCE REPORT — {quote_label}")
    c_t.font = font_title; c_t.fill = fill_hdr; c_t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    for ri, (k1, v1, k2, v2) in enumerate([
        ("Quoted Basic Sales (INR)", v_sum["basic_quoted_total"], "Estimated Purchase Cost (INR)", v_sum["tot_est_purchase"]),
        ("Actual Paid Cost (INR)", v_sum["tot_actual_paid"], "Total Cost Variance (INR)", v_sum["tot_cost_variance"]),
        ("Estimated Profit (INR)", v_sum["est_profit"], "True Realized Profit (INR)", v_sum["realized_profit"]),
    ], start=3):
        ws.cell(row=ri, column=1, value=k1).font = font_bold
        c1 = ws.cell(row=ri, column=3, value=round(v1, 2)); c1.font = font_bold; c1.number_format = "#,##0.00"
        ws.cell(row=ri, column=5, value=k2).font = font_bold
        c2 = ws.cell(row=ri, column=8, value=round(v2, 2)); c2.font = font_bold; c2.number_format = "#,##0.00"

    hdr_r = 7
    cols = list(var_df.columns)
    for ci, col_name in enumerate(cols, start=1):
        c = ws.cell(row=hdr_r, column=ci, value=col_name)
        c.font = font_hdr; c.fill = fill_hdr; c.alignment = Alignment(horizontal="center", vertical="center"); c.border = bdr
    ws.row_dimensions[hdr_r].height = 24

    for ri, (_, r) in enumerate(var_df.iterrows(), start=hdr_r + 1):
        r_fill = fill_red if r["Status"] == "🔴 Overrun" else (fill_green if r["Status"] == "🟢 Saved" else None)
        for ci, col_name in enumerate(cols, start=1):
            c = ws.cell(row=ri, column=ci, value=r[col_name])
            c.font = font_data; c.border = bdr
            if r_fill:
                c.fill = r_fill
            if isinstance(r[col_name], (int, float)):
                c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right")
    for ci in range(1, len(cols) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 40 if cols[ci - 1] == "Sub Material" else 16
    ws.freeze_panes = "A8"
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf


# ============================================================
# 🚚 1-CLICK DISPATCH PACK (PACKING LIST + QR CARTON LABELS)
# ============================================================
def build_packing_list_excel(pack_df: pd.DataFrame, dmeta: dict) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Packing_List"

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_cat = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_data = Font(name="Calibri", size=10, color="000000")
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_box = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin = Side(style="thin", color="BFBFBF")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:G1")
    c_t = ws.cell(row=1, column=1, value=f"{dmeta['company_name'].upper()} — SITE PACKING LIST & DELIVERY CHALLAN")
    c_t.font = font_title; c_t.fill = fill_hdr; c_t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    for r_i, (k1, v1, k2, v2) in enumerate([
        ("Challan / DC No:", dmeta["challan_no"], "Dispatch Date:", dmeta["dispatch_date"]),
        ("Quotation / Job Ref:", f"{dmeta['annexure_no']} (Rev {dmeta['revision']})", "Vehicle / LR No:", dmeta["vehicle_no"]),
        ("Customer:", dmeta["customer"], "Transporter:", dmeta["transporter"]),
        ("Project / Site:", dmeta["project"], "Total Cartons:", str(pack_df["Box No"].nunique())),
    ], start=3):
        ws.cell(row=r_i, column=1, value=k1).font = font_cat
        ws.merge_cells(start_row=r_i, start_column=2, end_row=r_i, end_column=4)
        ws.cell(row=r_i, column=2, value=v1).font = font_data
        ws.cell(row=r_i, column=5, value=k2).font = font_cat
        ws.merge_cells(start_row=r_i, start_column=6, end_row=r_i, end_column=7)
        ws.cell(row=r_i, column=6, value=v2).font = font_data

    hdr_row = 8
    headers = ["Box No", "Sr", "Main Material Group", "Material Description", "Dispatch QTY", "Gross Wt / Remark", "Site Check"]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=hdr_row, column=ci, value=h)
        c.font = font_hdr; c.fill = fill_hdr; c.alignment = Alignment(horizontal="center", vertical="center"); c.border = bdr
    ws.row_dimensions[hdr_row].height = 24

    cur_r = hdr_row + 1
    for box_no, grp in pack_df.groupby("Box No", sort=True):
        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
        ws.cell(row=cur_r, column=1, value=f"{box_no}  —  {len(grp)} Line Item(s)  |  Total Units: {grp['Dispatch QTY'].sum():,.0f}").font = font_cat
        for ci in range(1, 8):
            ws.cell(row=cur_r, column=ci).fill = fill_box; ws.cell(row=cur_r, column=ci).border = bdr
        cur_r += 1
        for sr, (_, item) in enumerate(grp.iterrows(), start=1):
            for ci, v in enumerate([box_no, sr, item["Main Material"], item["Sub Material"], float(item["Dispatch QTY"]), item["Pack / Remark"], "[   ] OK"], start=1):
                cell = ws.cell(row=cur_r, column=ci, value=v)
                cell.font = font_data; cell.border = bdr
                if ci in (1, 2, 7):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif ci == 5:
                    cell.number_format = "#,##0.##"; cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cur_r += 1

    cur_r += 2
    ws.cell(row=cur_r, column=1, value="Packed By (Store): ______________________").font = font_cat
    ws.cell(row=cur_r, column=5, value="Received at Site (Sign & Stamp): ______________________").font = font_cat

    for ci, w in {1: 12, 2: 6, 3: 26, 4: 54, 5: 14, 6: 22, 7: 14}.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A9"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf


def build_packing_list_pdf(pack_df: pd.DataFrame, dmeta: dict, logo_bytes: bytes = None) -> io.BytesIO:
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    _pdf_add_logo_header(pdf, f"{dmeta.get('company_name', 'DISPATCH')} - PACKING LIST / CHALLAN", logo_bytes=logo_bytes)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "B", 8.5); _pdf_cell(pdf, 32, 6, "Challan / DC No:", border=1)
    pdf.set_font("Helvetica", "", 8.5);  _pdf_cell(pdf, 63, 6, safe_pdf_text(dmeta["challan_no"]), border=1)
    pdf.set_font("Helvetica", "B", 8.5); _pdf_cell(pdf, 30, 6, "Dispatch Date:", border=1)
    pdf.set_font("Helvetica", "", 8.5);  _pdf_cell(pdf, 0, 6, safe_pdf_text(dmeta["dispatch_date"]), border=1, new_line=True)

    pdf.set_font("Helvetica", "B", 8.5); _pdf_cell(pdf, 32, 6, "Customer:", border=1)
    pdf.set_font("Helvetica", "", 8.5);  _pdf_cell(pdf, 63, 6, safe_pdf_text(dmeta["customer"][:36]), border=1)
    pdf.set_font("Helvetica", "B", 8.5); _pdf_cell(pdf, 30, 6, "Vehicle / LR:", border=1)
    pdf.set_font("Helvetica", "", 8.5);  _pdf_cell(pdf, 0, 6, safe_pdf_text(dmeta["vehicle_no"][:28]), border=1, new_line=True)

    pdf.set_font("Helvetica", "B", 8.5); _pdf_cell(pdf, 32, 6, "Project / Site:", border=1)
    pdf.set_font("Helvetica", "", 8.5);  _pdf_cell(pdf, 108, 6, safe_pdf_text(dmeta["project"][:62]), border=1)
    pdf.set_font("Helvetica", "B", 8.5); _pdf_cell(pdf, 28, 6, "Total Boxes:", border=1)
    pdf.set_font("Helvetica", "B", 9);   _pdf_cell(pdf, 0, 6, str(pack_df["Box No"].nunique()), border=1, align="C", new_line=True)
    pdf.ln(3)

    widths = [18, 9, 98, 18, 31, 16]
    headers = ["Box No", "Sr", "Material Description", "QTY", "Pack / Remark", "Check"]
    aligns = ["C", "C", "L", "R", "L", "C"]

    def draw_pk_hdr():
        pdf.set_x(pdf.l_margin); pdf.set_fill_color(31, 78, 120); pdf.set_text_color(255, 255, 255); pdf.set_font("Helvetica", "B", 8)
        for w, h in zip(widths, headers):
            _pdf_cell(pdf, w, 7, h, border=1, align="C", fill=True)
        pdf.ln(); pdf.set_text_color(0, 0, 0); pdf.set_font("Helvetica", "", 7.5)

    draw_pk_hdr()
    for box_no, grp in pack_df.groupby("Box No", sort=True):
        if pdf.get_y() + 12 > pdf.page_break_trigger:
            pdf.add_page(); draw_pk_hdr()
        pdf.set_x(pdf.l_margin); pdf.set_fill_color(217, 225, 242); pdf.set_font("Helvetica", "B", 8)
        cats = ", ".join(dict.fromkeys(grp["Main Material"].tolist()))[:75]
        _pdf_cell(pdf, sum(widths), 6.2, safe_pdf_text(f"{box_no}  ({len(grp)} items)  |  {cats}"), border=1, fill=True, new_line=True)

        pdf.set_font("Helvetica", "", 7.5)
        for sr, (_, item) in enumerate(grp.iterrows(), start=1):
            _draw_wrapped_table_row(
                pdf, widths=widths,
                values=[str(box_no), str(sr), str(item["Sub Material"]), f"{float(item['Dispatch QTY']):g}", str(item["Pack / Remark"]), "[  ]"],
                aligns=aligns, line_h=4.0, min_h=6.2, fill=False, on_page_break=draw_pk_hdr,
            )

    if pdf.get_y() + 25 > pdf.page_break_trigger:
        pdf.add_page()
    pdf.ln(8); pdf.set_font("Helvetica", "B", 8.5)
    _pdf_cell(pdf, 95, 6, "Packed & Verified By (Store): _____________________")
    _pdf_cell(pdf, 95, 6, "Received at Site (Sign & Stamp): _____________________", new_line=True)

    raw_pdf = pdf.output() if IS_FPDF2 else pdf.output(dest="S")
    pdf_bytes = raw_pdf.encode("latin-1") if isinstance(raw_pdf, str) else bytes(raw_pdf)
    buf = io.BytesIO(pdf_bytes); buf.seek(0)
    return buf


def build_qr_carton_labels_pdf(pack_df: pd.DataFrame, dmeta: dict) -> io.BytesIO:
    """Generates a printable A4 2x3 sticker sheet PDF (6 carton QR labels per page)."""
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=False)

    boxes = list(pack_df.groupby("Box No", sort=True))
    total_boxes = len(boxes)
    card_w, card_h = 90.0, 86.0
    x_positions, y_positions = [12.0, 108.0], [12.0, 104.0, 196.0]

    for idx, (box_no, grp) in enumerate(boxes):
        slot = idx % 6
        if slot == 0:
            pdf.add_page()
        x0, y0 = x_positions[slot % 2], y_positions[slot // 2]

        pdf.set_draw_color(31, 78, 120); pdf.set_line_width(0.6); pdf.rect(x0, y0, card_w, card_h)
        pdf.set_fill_color(31, 78, 120); pdf.rect(x0, y0, card_w, 10, style="F")
        pdf.set_xy(x0 + 2, y0 + 1.5); pdf.set_text_color(255, 255, 255); pdf.set_font("Helvetica", "B", 9.5)
        _pdf_cell(pdf, card_w - 4, 7, safe_pdf_text(f"{dmeta['company_name'][:26]}  |  {box_no} ({idx+1}/{total_boxes})"))

        cats = ", ".join(dict.fromkeys(grp["Main Material"].tolist()))
        preview_items = "; ".join([f"{r['Sub Material'][:26]} x{float(r['Dispatch QTY']):g}" for _, r in grp.head(6).iterrows()])
        qr_payload = f"DC:{dmeta['challan_no']}|JOB:{dmeta['annexure_no']}-R{dmeta['revision']}|BOX:{box_no}({idx+1}/{total_boxes})|CUST:{dmeta['customer'][:25]}|ITEMS:{len(grp)}|{preview_items}"

        qr_x, qr_y, qr_size = x0 + card_w - 32.0, y0 + 13.0, 29.0
        if HAS_QRCODE:
            tmp_qr = None
            try:
                qr_img = qrcode.make(qr_payload)
                with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
                    qr_img.save(tf.name); tmp_qr = tf.name
                pdf.image(tmp_qr, x=qr_x, y=qr_y, w=qr_size, h=qr_size)
            finally:
                if tmp_qr and os.path.exists(tmp_qr):
                    try: os.remove(tmp_qr)
                    except Exception: pass
        else:
            pdf.set_draw_color(180, 180, 180); pdf.rect(qr_x, qr_y, qr_size, qr_size)
            pdf.set_xy(qr_x + 2, qr_y + 11); pdf.set_text_color(120, 120, 120); pdf.set_font("Helvetica", "", 6.5)
            _pdf_cell(pdf, qr_size - 4, 4, "Install qrcode", align="C")

        pdf.set_text_color(0, 0, 0); info_w = card_w - 36.0
        for row_y, fnt, sz, txt in [
            (13.0, "B", 8,   f"DC: {dmeta['challan_no'][:22]}"),
            (18.0, "",  7.5, f"Job: {dmeta['annexure_no']} (Rev {dmeta['revision']})"),
            (23.0, "B", 7.5, f"To: {dmeta['customer'][:26]}"),
            (28.0, "",  7,   f"Site: {dmeta['project'][:28]}"),
            (33.0, "B", 7.5, f"Group: {cats[:26]}"),
            (38.0, "",  7,   f"Date: {dmeta['dispatch_date']} | Items: {len(grp)}"),
        ]:
            pdf.set_xy(x0 + 2.5, y0 + row_y); pdf.set_font("Helvetica", fnt, sz)
            _pdf_cell(pdf, info_w, 4.5, safe_pdf_text(txt))

        pdf.set_draw_color(200, 200, 200); pdf.set_line_width(0.3); pdf.line(x0 + 2, y0 + 44.5, x0 + card_w - 2, y0 + 44.5)
        pdf.set_xy(x0 + 2.5, y0 + 46.0); pdf.set_font("Helvetica", "B", 7); _pdf_cell(pdf, card_w - 5, 4, "BOX CONTENTS:")

        pdf.set_font("Helvetica", "", 6.5); cur_y = y0 + 50.5
        for _, r_it in grp.head(7).iterrows():
            pdf.set_xy(x0 + 2.5, cur_y)
            _pdf_cell(pdf, card_w - 5, 4.2, safe_pdf_text(f"- {str(r_it['Sub Material'])[:44]}  (Qty: {float(r_it['Dispatch QTY']):g})"))
            cur_y += 4.3
        if len(grp) > 7:
            pdf.set_xy(x0 + 2.5, cur_y); pdf.set_font("Helvetica", "I", 6.5)
            _pdf_cell(pdf, card_w - 5, 4, f"... + {len(grp) - 7} more item(s) — see Packing List")

    raw_pdf = pdf.output() if IS_FPDF2 else pdf.output(dest="S")
    pdf_bytes = raw_pdf.encode("latin-1") if isinstance(raw_pdf, str) else bytes(raw_pdf)
    buf = io.BytesIO(pdf_bytes); buf.seek(0)
    return buf


# ============================================================
# MANAGER LOCK, SHARE SUMMARY & ANALYTICS HELPERS
# ============================================================
def get_admin_pin() -> str:
    try:
        if "admin_pin" in st.secrets:
            return str(st.secrets["admin_pin"]).strip()
    except Exception:
        pass
    return "1234"  # Set admin_pin = "YOUR_PIN" in Streamlit Cloud Secrets to change


def render_manager_sidebar() -> bool:
    if "is_manager" not in st.session_state:
        st.session_state["is_manager"] = False
    if "approver_name" not in st.session_state:
        st.session_state["approver_name"] = ""

    with st.sidebar:
        st.markdown("### 🔐 Access & Manager Lock")
        if st.session_state["is_manager"]:
            st.success(f"🔓 **Manager Mode Unlocked**\n\nSigned in as: `{st.session_state['approver_name'] or 'Manager'}`")
            if st.button("🔒 Lock Costing & Admin", width="stretch"):
                st.session_state["is_manager"] = False
                st.rerun()
        else:
            st.warning("🔒 **Sales / Estimation Mode**\n\nPurchase rates, Profit %, Internal Excel, Mastersheet edits & Cloud Sync are protected.")
            mgr_name = st.text_input("Approver / Manager Name", placeholder="e.g. Sumit Sir / Pankaj Sir", key="mgr_name_in")
            pin_in = st.text_input("Manager PIN", type="password", key="mgr_pin_in")
            if st.button("🔓 Unlock Manager Mode", type="primary", width="stretch"):
                if pin_in.strip() == get_admin_pin():
                    st.session_state["is_manager"] = True
                    st.session_state["approver_name"] = mgr_name.strip() or "Manager"
                    st.rerun()
                else:
                    st.error("❌ Incorrect PIN.")
    return bool(st.session_state["is_manager"])


def build_share_summary_text(meta: dict, summary: dict, item_count: int) -> str:
    ref = f"QTN-{meta['annexure_no']}-Rev{meta['revision']}"
    lines = [
        f"Dear {meta.get('customer') or 'Sir/Madam'},",
        "",
        f"Please find below the commercial quotation summary from *{meta.get('company_name', 'Our Company')}*:",
        "",
        f"*Quotation Ref:* {ref}",
        f"*Date:* {meta.get('quote_date', '')}",
        f"*Project:* {meta.get('project') or '-'}",
        f"*Total Sundry Items:* {item_count}",
        f"*Basic Material Total:* Rs. {summary['basic_total']:,.2f}",
    ]
    if summary["pf_pct"] > 0:
        lines.append(f"*Packing & Forwarding ({summary['pf_pct']:g}%):* Rs. {summary['pf_amount']:,.2f}")
    lines.extend(
        [
            f"*GST ({summary['gst_pct']:g}%):* Rs. {summary['gst_amount']:,.2f}",
            f"*Grand Total (Incl. GST):* Rs. {summary['grand_total_incl_gst']:,.2f}",
            "",
            "The detailed PDF/Excel quotation is attached for your review and approval.",
            "",
            "Regards,",
            meta.get("company_name", "Sales & Estimation Team"),
        ]
    )
    return "\n".join(lines)


def render_analytics_dashboard(history_list: list, is_manager: bool):
    st.subheader("📈 BOM vs. Quotation Analytics Dashboard")
    if not history_list:
        st.info("Save at least one quotation in **History** to see category spend, customer pipeline, top items, and margin trends.")
        return

    hist_rows, item_rows = [], []
    for h in history_list:
        items_df = pd.DataFrame(h.get("items", []))
        if items_df.empty:
            continue
        calc_h, sum_h = compute_commercials(
            items_df,
            float(h.get("profit_pct", 12.0)),
            float(h.get("pf_pct", 0.0)),
            float(h.get("gst_pct", 18.0)),
        )
        hist_rows.append(
            {
                "Quote": f"{h.get('annexure_no', '')}-R{h.get('revision', 0)}",
                "Date": h.get("created_at", "")[:10],
                "Customer": h.get("customer") or "Unspecified",
                "Items": len(calc_h),
                "Basic Total": sum_h["basic_total"],
                "Grand Total (Incl. GST)": sum_h["grand_total_incl_gst"],
                "Net Purchase": sum_h["total_purchase"],
                "Net Profit": sum_h["net_profit_total"],
                "Approved": "✅ Approved" if h.get("manager_approved") else "⏳ Pending",
                "Approved By": h.get("approved_by", "-"),
            }
        )
        for _, r in calc_h.iterrows():
            item_rows.append(
                {
                    "Main Material": r["main_material"],
                    "Sub Material": r["sub_material"],
                    "QTY": float(r["qty"]),
                    "Quoted Value": float(r["Total Amnt"]),
                    "Net Profit": float(r["Net Profit"]),
                }
            )

    if not hist_rows:
        st.warning("Saved quotations have no line items to analyze.")
        return

    df_h = pd.DataFrame(hist_rows)
    df_i = pd.DataFrame(item_rows)

    a1, a2, a3, a4 = st.columns(4)
    a1.metric("Saved Quotations", len(df_h))
    a2.metric("Total Pipeline (Incl. GST)", f"₹ {df_h['Grand Total (Incl. GST)'].sum():,.2f}")
    if is_manager:
        a3.metric("Total Est. Net Profit", f"₹ {df_h['Net Profit'].sum():,.2f}")
        avg_m = (df_h["Net Profit"].sum() / df_h["Net Purchase"].sum() * 100.0) if df_h["Net Purchase"].sum() > 0 else 0.0
        a4.metric("Weighted Avg Margin", f"{avg_m:.1f}%")
    else:
        a3.metric("Total Est. Net Profit", "🔒 Manager Only")
        a4.metric("Approved Quotes", int((df_h["Approved"] == "✅ Approved").sum()))

    ch1, ch2 = st.columns(2)
    with ch1:
        st.markdown("#### 🧱 Category-Wise Quoted Value (Main Material)")
        st.bar_chart(df_i.groupby("Main Material")["Quoted Value"].sum().sort_values(ascending=False))
    with ch2:
        st.markdown("#### 🏢 Customer-Wise Quotation Pipeline (Incl. GST)")
        st.bar_chart(df_h.groupby("Customer")["Grand Total (Incl. GST)"].sum().sort_values(ascending=False))

    st.markdown("#### 🏆 Top 10 Most Quoted Sub-Materials (by Value)")
    top_items = (
        df_i.groupby("Sub Material", as_index=False)
        .agg(
            Times_Quoted=("QTY", "count"),
            Total_QTY=("QTY", "sum"),
            Total_Value=("Quoted Value", "sum"),
            Total_Profit=("Net Profit", "sum"),
        )
        .sort_values("Total_Value", ascending=False)
        .head(10)
    )
    if not is_manager:
        top_items = top_items.drop(columns=["Total_Profit"])
    st.dataframe(top_items, width="stretch", hide_index=True)

    st.markdown("#### 📅 Quotation Value & Cost Trend")
    trend_cols = ["Basic Total", "Net Purchase", "Net Profit"] if is_manager else ["Basic Total", "Grand Total (Incl. GST)"]
    st.line_chart(df_h.iloc[::-1].set_index("Quote")[trend_cols])


# ============================================================
# MAIN BOOTSTRAP, PERSISTENT REVIEW STATE & HEADER
# ============================================================
bootstrap_from_cloud_once()

master_df = load_mastersheet()
store_stock_df = load_store_stock()
alias_df = load_aliases()
history_list = load_history()
cloud_cfg = load_cloud_config()
logo_bytes = load_logo_bytes()
is_manager = render_manager_sidebar()

# Persistent dicts so filtering review cards NEVER loses any Yes/No selection
for _skey in ("rev_decisions", "rev_selected_opt", "rev_search_all", "rev_selected_all"):
    if _skey not in st.session_state:
        st.session_state[_skey] = {}


def _sync_decision(uid):
    st.session_state["rev_decisions"][uid] = st.session_state[f"yn_{uid}"]


def _sync_opt(uid):
    st.session_state["rev_selected_opt"][uid] = st.session_state[f"sel_{uid}"]


def _sync_search_all(uid):
    st.session_state["rev_search_all"][uid] = st.session_state[f"all_{uid}"]


def _sync_all_opt(uid):
    st.session_state["rev_selected_all"][uid] = st.session_state[f"sel_all_{uid}"]


cloud_badge = "☁️ Google Sheets Auto-Sync ON" if (cloud_cfg.get("enabled") and cloud_cfg.get("auto_sync")) else "💻 Local Offline Mode"

st.markdown(
    f"""
    <div class="main-header">
        <h1>📊 SundryQuote Pro — Enterprise BOM Quotation System</h1>
        <p>Alias Memory • Vendor-Discount Profit Engine • Zero-Overlap Branded PDF & Excel • Rev-vs-Rev Comparison • {cloud_badge}</p>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_quote, tab_master, tab_stock, tab_alias, tab_history, tab_exec, tab_analytics, tab_cloud = st.tabs(
    [
        "🚀 Generate Quotation",
        f"🗄️ Mastersheet ({len(master_df)})",
        f"🏭 Store Stock ({len(store_stock_df)})",
        f"🧠 Alias Memory ({len(alias_df)})",
        f"📜 History & Compare ({len(history_list)})",
        "🛠️ Execution & Audit",
        "📈 Analytics",
        "☁️ Cloud Sync & Secrets",
    ]
)


# ============================================================
# TAB 1: QUOTATION GENERATOR
# ============================================================
with tab_quote:
    loaded_rev = st.session_state.get("loaded_history_quote")
    if loaded_rev:
        st.info(
            f"📂 **Revision Mode Active:** Loaded `Annexure {loaded_rev['annexure_no']} (Rev {loaded_rev['revision']})` "
            f"for **{loaded_rev.get('customer', 'N/A')}**. Edit rates/commercials below and save as the next revision."
        )
        if st.button("❌ Exit Revision Mode & Upload New BOM"):
            del st.session_state["loaded_history_quote"]
            st.rerun()

    if master_df.empty and not loaded_rev:
        st.warning("Your Mastersheet is empty. Add or import items in the **Mastersheet** tab first.")
    else:
        all_included = []
        excluded_rows = []
        auto_meta = {"project": "", "customer": "", "location": "", "job_no": ""}

        if loaded_rev:
            auto_meta = {
                "project": loaded_rev.get("project", ""),
                "customer": loaded_rev.get("customer", ""),
                "location": loaded_rev.get("location", ""),
                "job_no": loaded_rev.get("annexure_no", ""),
            }
            all_included = loaded_rev.get("items", [])
            combine_dupes = False
        else:
            col_left, col_right = st.columns([2, 1.15])
            with col_left:
                input_mode = st.radio(
                    "BOM Input Source:",
                    ["📁 Upload BOM File(s)", "💬 Paste WhatsApp / Raw Text Inquiry"],
                    horizontal=True,
                    key="bom_input_mode",
                )
                uploaded_boms = []
                wa_parsed_df = pd.DataFrame()
                if input_mode.startswith("📁"):
                    uploaded_boms = st.file_uploader(
                        "Upload one or more BOM files (Excel .xlsx/.xlsm/.xls, CSV, PDF, or Word .docx)",
                        type=["xlsx", "xlsm", "xls", "csv", "tsv", "txt", "pdf", "docx"],
                        accept_multiple_files=True,
                    )
                else:
                    wa_raw = st.text_area(
                        "Paste WhatsApp / Email Requirement List:",
                        height=135,
                        placeholder="Example:\n25 nos M20 DC gland, 300 pin lug 2.5sqmm, 5 pkt cable tie 300mm\n1. REDUCER M32(M) X M20(F) - 15 nos\n2. SLEEVE 3.2 MM DIA 1 COIL - 100 MTR (2 coils)",
                        key="wa_raw_text_in",
                    )
                    if wa_raw.strip():
                        wa_parsed_df = parse_whatsapp_inquiry(wa_raw)
                        if not wa_parsed_df.empty:
                            with st.expander(f"✏️ Parsed {len(wa_parsed_df)} Inquiry Item(s) — Verify/Edit Before Matching", expanded=False):
                                wa_parsed_df = st.data_editor(
                                    wa_parsed_df,
                                    num_rows="dynamic",
                                    width="stretch",
                                    hide_index=True,
                                    key="wa_parsed_editor",
                                )
                            # Clean up manually added / blank cells so downstream matching never sees None
                            wa_parsed_df = wa_parsed_df.copy()
                            wa_parsed_df["main_material"] = wa_parsed_df["main_material"].fillna("").astype(str).str.strip().replace("", "WHATSAPP INQUIRY")
                            wa_parsed_df["sub_material"] = wa_parsed_df["sub_material"].fillna("").astype(str).str.strip()
                            wa_parsed_df["qty"] = pd.to_numeric(wa_parsed_df["qty"], errors="coerce").fillna(0.0)
                            wa_parsed_df["source"] = wa_parsed_df["source"].fillna("").astype(str).replace("", "WhatsApp Inquiry (manual row)")
                            wa_parsed_df = wa_parsed_df[wa_parsed_df["sub_material"] != ""].reset_index(drop=True)
            with col_right:
                ignore_hidden = st.checkbox("Ignore hidden Excel rows & sheets", value=True)
                use_alias_memory = st.checkbox("Use Auto-Learning Alias Memory", value=True)
                only_bom_named = st.checkbox("Only detect sheets/files with 'BOM' in name", value=True)
                c_o1, c_o2 = st.columns(2)
                with c_o1:
                    combine_dupes = st.checkbox("Combine duplicate items", value=True)
                with c_o2:
                    skip_zero_qty = st.checkbox("Skip 0 / NA qty", value=True)

            if uploaded_boms or not wa_parsed_df.empty:
                all_sources = {}
                total_hidden_rows = 0
                total_hidden_sheets = 0

                if not wa_parsed_df.empty:
                    all_sources["💬 WhatsApp / Raw Text Inquiry"] = (
                        wa_parsed_df,
                        {"project": "", "customer": "", "location": "", "job_no": ""},
                    )

                for f in uploaded_boms:
                    parsed_map, h_rows, h_sheets = read_any_bom_file(f, ignore_hidden=ignore_hidden)
                    total_hidden_rows += h_rows
                    total_hidden_sheets += h_sheets
                    for label, (df_p, meta_p) in parsed_map.items():
                        all_sources[label] = (df_p, meta_p)
                        for mk in ("job_no", "customer", "project", "location"):
                            if not auto_meta[mk] and meta_p.get(mk):
                                auto_meta[mk] = meta_p[mk]

                if ignore_hidden and (total_hidden_rows > 0 or total_hidden_sheets > 0):
                    st.success(f"🧹 Automatically skipped **{total_hidden_rows} hidden row(s)** and **{total_hidden_sheets} hidden sheet(s)**.")

                if only_bom_named and uploaded_boms:
                    all_sources = filter_bom_sources(all_sources, only_bom_named=True)

                if not all_sources:
                    st.error("Could not detect a BOM table with Description and QTY columns in the uploaded file(s).")
                else:
                    selected_sources = st.multiselect(
                        "Detected BOM Sheets / Files:",
                        options=list(all_sources.keys()),
                        default=list(all_sources.keys()),
                    )

                    if selected_sources:
                        bom_raw_combined = pd.concat([all_sources[s][0] for s in selected_sources], ignore_index=True)
                        zero_qty_count = int((bom_raw_combined["qty"] <= 0).sum())
                        bom_combined = bom_raw_combined[bom_raw_combined["qty"] > 0].reset_index(drop=True) if skip_zero_qty else bom_raw_combined.copy()
                        if skip_zero_qty and zero_qty_count > 0:
                            st.caption(f"ℹ️ Filtered out **{zero_qty_count}** row(s) with `0`, blank, or `NA` quantity.")

                        if combine_dupes and not bom_combined.empty:
                            bom_combined["_strict_key"] = bom_combined["sub_material"].apply(strict_alnum_key)
                            bom_combined = (
                                bom_combined.groupby("_strict_key", sort=False, as_index=False)
                                .agg(
                                    main_material=("main_material", "first"),
                                    sub_material=("sub_material", "first"),
                                    qty=("qty", "sum"),
                                    source=("source", lambda x: " | ".join(dict.fromkeys(x))),
                                )
                                .drop(columns=["_strict_key"])
                            )

                        master_indexed = master_df.copy()
                        master_indexed["_strict_key"] = master_indexed["sub_material"].apply(strict_alnum_key)
                        master_lookup = (
                            master_indexed.drop_duplicates(subset=["_strict_key"], keep="first")
                            .set_index("_strict_key")
                            .to_dict(orient="index")
                        )
                        alias_lookup = (
                            dict(zip(alias_df["bom_strict_key"], alias_df["master_strict_key"]))
                            if (use_alias_memory and not alias_df.empty)
                            else {}
                        )

                        exact_rows, alias_rows, unmatched_rows = [], [], []

                        for idx, row in bom_combined.iterrows():
                            k = strict_alnum_key(row["sub_material"])
                            if k in master_lookup:
                                m = master_lookup[k]
                                exact_rows.append(
                                    {
                                        "bom_main": row["main_material"],
                                        "bom_sub": row["sub_material"],
                                        "main_material": m["main_material"],
                                        "sub_material": m["sub_material"],
                                        "qty": float(row["qty"]),
                                        "purchase_price": float(m["purchase_price"]),
                                        "discount": float(m["discount"]),
                                        "match_status": "Exact Auto-Match",
                                        "source": row["source"],
                                    }
                                )
                            elif k in alias_lookup and alias_lookup[k] in master_lookup:
                                m = master_lookup[alias_lookup[k]]
                                alias_rows.append(
                                    {
                                        "bom_main": row["main_material"],
                                        "bom_sub": row["sub_material"],
                                        "main_material": m["main_material"],
                                        "sub_material": m["sub_material"],
                                        "qty": float(row["qty"]),
                                        "purchase_price": float(m["purchase_price"]),
                                        "discount": float(m["discount"]),
                                        "match_status": "Learned Alias Auto-Match",
                                        "source": row["source"],
                                    }
                                )
                            else:
                                suggestions = get_top_close_matches(row["sub_material"], row["main_material"], master_df, top_n=5)
                                unmatched_rows.append(
                                    {
                                        "uid": f"{idx}_{k[:20]}",
                                        "bom_main": row["main_material"],
                                        "bom_sub": row["sub_material"],
                                        "qty": float(row["qty"]),
                                        "source": row["source"],
                                        "suggestions": suggestions,
                                    }
                                )

                        # Compute live Yes / No counts BEFORE drawing top summary headers
                        yes_review_count = sum(
                            1 for u in unmatched_rows
                            if st.session_state["rev_decisions"].get(u["uid"], "No (Exclude)") == "Yes (Include)"
                        )
                        no_review_count = len(unmatched_rows) - yes_review_count
                        total_going_in = len(exact_rows) + len(alias_rows) + yes_review_count

                        # Row 1 KPIs: Automatic Matching Summary
                        m1, m2, m3, m4 = st.columns(4)
                        m1.metric("Active BOM Items", len(bom_combined))
                        m2.metric("✅ Exact Auto-Matched", len(exact_rows))
                        m3.metric("🧠 Alias Auto-Matched", len(alias_rows))
                        m4.metric("⚠️ Needs Review", len(unmatched_rows))

                        # Row 2 KPIs: Live Review Decision Counters (updates on every Yes/No click!)
                        if unmatched_rows:
                            r1, r2, r3 = st.columns(3)
                            r1.metric("🟢 Review: Yes (Included)", yes_review_count)
                            r2.metric("🔴 Review: No (Excluded)", no_review_count)
                            r3.metric("📦 Total Items in Quotation", total_going_in)

                        approved_close_rows = []
                        if unmatched_rows:
                            st.subheader("🔍 Review Unmatched BOM Items (Close-Match Approval)")

                            b1, b2, b3 = st.columns([2.2, 1.1, 1.7])
                            with b1:
                                if st.button("✅ Accept Safe High-Confidence (≥ 80% & No Size Mismatch)"):
                                    for u in unmatched_rows:
                                        if u["suggestions"] and u["suggestions"][0]["score"] >= 80.0 and not u["suggestions"][0]["num_mismatch"]:
                                            st.session_state["rev_decisions"][u["uid"]] = "Yes (Include)"
                                            st.session_state[f"yn_{u['uid']}"] = "Yes (Include)"
                                    st.rerun()
                            with b2:
                                if st.button("❌ Reject All"):
                                    for u in unmatched_rows:
                                        st.session_state["rev_decisions"][u["uid"]] = "No (Exclude)"
                                        st.session_state[f"yn_{u['uid']}"] = "No (Exclude)"
                                    st.rerun()
                            with b3:
                                review_filter = st.selectbox(
                                    "Filter Review List:",
                                    options=["Show All", "🟢 Only Yes (Included)", "🔴 Only No (Excluded)"],
                                    label_visibility="collapsed",
                                )

                            all_master_records = master_df.to_dict(orient="records")

                            for i, u in enumerate(unmatched_rows, start=1):
                                uid = u["uid"]
                                top_sugg = u["suggestions"]
                                saved_dec = st.session_state["rev_decisions"].get(uid, "No (Exclude)")
                                saved_search_all = st.session_state["rev_search_all"].get(uid, False)
                                saved_opt = st.session_state["rev_selected_opt"].get(uid, 0)
                                saved_all_opt = st.session_state["rev_selected_all"].get(uid, 0)

                                is_yes = saved_dec == "Yes (Include)"

                                # Determine whether to display this card under current filter
                                show_card = (
                                    review_filter == "Show All"
                                    or (review_filter.startswith("🟢") and is_yes)
                                    or (review_filter.startswith("🔴") and not is_yes)
                                )

                                if show_card:
                                    # Sync widget keys cleanly before drawing
                                    st.session_state[f"yn_{uid}"] = saved_dec
                                    st.session_state[f"all_{uid}"] = saved_search_all
                                    st.session_state[f"sel_{uid}"] = min(saved_opt, max(0, len(top_sugg) - 1))
                                    st.session_state[f"sel_all_{uid}"] = min(saved_all_opt, max(0, len(all_master_records) - 1))

                                    card_cls = "bom-card-yes" if is_yes else "bom-card-no"
                                    pill_html = (
                                        '<span class="pill-yes">✅ INCLUDED IN QUOTATION</span>'
                                        if is_yes
                                        else '<span class="pill-no">❌ EXCLUDED FROM QUOTATION</span>'
                                    )
                                    master_box_cls = "master-name-box-yes" if is_yes else "master-name-box-no"

                                    with st.container(border=True):
                                        c_top_l, c_top_r = st.columns([3.6, 1.4])
                                        with c_top_l:
                                            st.markdown(
                                                f'<div class="{card_cls}">'
                                                f'{pill_html}'
                                                f'<div class="bom-title-text">{i}. BOM Item: {u["bom_sub"]}</div>'
                                                f'<div class="bom-meta-text">Category: <b>{u["bom_main"]}</b> &nbsp;•&nbsp; QTY: <b>{u["qty"]:g}</b> &nbsp;•&nbsp; Source: <code>{u["source"]}</code></div>'
                                                f'</div>',
                                                unsafe_allow_html=True,
                                            )
                                        with c_top_r:
                                            decision = st.radio(
                                                "Decision",
                                                options=["No (Exclude)", "Yes (Include)"],
                                                key=f"yn_{uid}",
                                                on_change=_sync_decision,
                                                args=(uid,),
                                                label_visibility="collapsed",
                                            )

                                        search_all = st.checkbox(
                                            "Search all Mastersheet items instead of Top 5",
                                            key=f"all_{uid}",
                                            on_change=_sync_search_all,
                                            args=(uid,),
                                        )

                                        if search_all:
                                            full_labels = [
                                                f"{r['sub_material']}  [Group: {r['main_material']} | ₹{r['purchase_price']:,.2f} | Disc {r['discount']:g}%]"
                                                for r in all_master_records
                                            ]
                                            chosen_idx = st.selectbox(
                                                "Select from full Mastersheet:",
                                                options=range(len(full_labels)),
                                                format_func=lambda x, lbls=full_labels: lbls[x],
                                                key=f"sel_all_{uid}",
                                                on_change=_sync_all_opt,
                                                args=(uid,),
                                            )
                                            rec = all_master_records[chosen_idx]
                                            bom_nums = extract_numbers(u["bom_sub"])
                                            m_nums = extract_numbers(rec["sub_material"])
                                            chosen_match = {
                                                "main_material": rec["main_material"],
                                                "sub_material": rec["sub_material"],
                                                "purchase_price": float(rec["purchase_price"]),
                                                "discount": float(rec["discount"]),
                                                "score": 100.0,
                                                "num_mismatch": bom_nums != m_nums,
                                                "bom_only_nums": sorted(bom_nums - m_nums),
                                                "master_only_nums": sorted(m_nums - bom_nums),
                                            }
                                        else:
                                            option_labels = [
                                                f"[{s['score']}%{' ⚠️ SIZE DIFF' if s['num_mismatch'] else ''}] {s['sub_material']}  (₹{s['purchase_price']:,.2f} | Disc {s['discount']:g}%)"
                                                for s in top_sugg
                                            ]
                                            selected_opt = st.selectbox(
                                                "Suggested Close Match:",
                                                options=range(len(option_labels)),
                                                format_func=lambda x, lbls=option_labels: lbls[x],
                                                key=f"sel_{uid}",
                                                on_change=_sync_opt,
                                                args=(uid,),
                                            )
                                            chosen_match = top_sugg[selected_opt]

                                        _purchase_disp = f"₹{chosen_match['purchase_price']:,.2f}" if is_manager else "🔒 Locked"
                                        st.markdown(
                                            f'<div class="{master_box_cls}">'
                                            f'<b>Selected Mastersheet Item ({chosen_match["score"]}% match):</b><br>'
                                            f'{chosen_match["sub_material"]}<br>'
                                            f'<span style="font-size:0.85rem;opacity:0.88;">'
                                            f'Group: <b>{chosen_match["main_material"]}</b> &nbsp;|&nbsp; '
                                            f'Purchase List: <b>{_purchase_disp}</b> &nbsp;|&nbsp; '
                                            f'Discount: <b>{chosen_match["discount"]:g}%</b></span>'
                                            f'</div>',
                                            unsafe_allow_html=True,
                                        )

                                        if chosen_match["num_mismatch"]:
                                            b_diff = ", ".join(chosen_match["bom_only_nums"]) or "None"
                                            m_diff = ", ".join(chosen_match["master_only_nums"]) or "None"
                                            st.markdown(
                                                f'<div class="warn-badge">⚠️ Size / Number Mismatch — BOM has [{b_diff}] vs Mastersheet has [{m_diff}]</div>',
                                                unsafe_allow_html=True,
                                            )
                                        else:
                                            st.markdown('<div class="safe-badge">✅ All numbers & sizes match</div>', unsafe_allow_html=True)

                                        with st.expander("➕ Not in Mastersheet? Add this exact BOM item to Mastersheet"):
                                            ac1, ac2, ac3, ac4 = st.columns([2, 1, 1, 1.2])
                                            with ac1:
                                                add_main = st.text_input("Main Material", value=u["bom_main"], key=f"am_{uid}")
                                            with ac2:
                                                add_price = st.number_input("Purchase ₹", min_value=0.0, value=0.0, step=1.0, key=f"ap_{uid}")
                                            with ac3:
                                                add_disc = st.number_input("Discount %", min_value=0.0, max_value=100.0, value=0.0, step=1.0, key=f"ad_{uid}")
                                            with ac4:
                                                st.write("")
                                                if st.button("Save to Master", key=f"ab_{uid}"):
                                                    new_row = pd.DataFrame(
                                                        [{"main_material": add_main.strip() or "GENERAL", "sub_material": u["bom_sub"], "purchase_price": float(add_price), "discount": float(add_disc)}]
                                                    )
                                                    save_mastersheet(pd.concat([master_df, new_row], ignore_index=True))
                                                    st.success("Added! Auto-matching now...")
                                                    st.rerun()
                                else:
                                    # Hidden by display filter — still resolve from persistent state!
                                    decision = saved_dec
                                    if saved_search_all and all_master_records:
                                        rec = all_master_records[min(saved_all_opt, len(all_master_records) - 1)]
                                        chosen_match = {
                                            "main_material": rec["main_material"],
                                            "sub_material": rec["sub_material"],
                                            "purchase_price": float(rec["purchase_price"]),
                                            "discount": float(rec["discount"]),
                                            "score": 100.0,
                                        }
                                    else:
                                        chosen_match = top_sugg[min(saved_opt, len(top_sugg) - 1)]

                                if decision == "Yes (Include)":
                                    approved_close_rows.append(
                                        {
                                            "bom_main": u["bom_main"],
                                            "bom_sub": u["bom_sub"],
                                            "main_material": chosen_match["main_material"],
                                            "sub_material": chosen_match["sub_material"],
                                            "qty": u["qty"],
                                            "purchase_price": chosen_match["purchase_price"],
                                            "discount": chosen_match["discount"],
                                            "match_status": f"User Approved Close Match ({chosen_match['score']}%)",
                                            "source": u["source"],
                                        }
                                    )
                                else:
                                    excluded_rows.append(
                                        {
                                            "BOM Main Material": u["bom_main"],
                                            "BOM Sub Material": u["bom_sub"],
                                            "QTY": u["qty"],
                                            "Source": u["source"],
                                            "Matched Mastersheet Item": top_sugg[0]["sub_material"] if top_sugg else "",
                                            "Status": "Excluded by User",
                                        }
                                    )

                            if approved_close_rows:
                                if st.button(f"🧠 Remember {len(approved_close_rows)} Approved Match(es) Forever in Alias Memory", type="secondary"):
                                    count_saved = learn_aliases([{"bom_sub": r["bom_sub"], "master_sub": r["sub_material"]} for r in approved_close_rows])
                                    st.success(f"✅ Saved {count_saved} alias rule(s)! Future BOMs will auto-match these automatically.")
                                    st.rerun()

                        all_included = exact_rows + alias_rows + approved_close_rows

        # ============================================================
        # COMMERCIAL SETTINGS, LOGO UPLOAD, MARGIN BREAKDOWN & EXPORTS
        # ============================================================
        if all_included:
            st.divider()
            st.subheader("🏢 Commercial Cover Details, Company Logo & Pricing")

            with st.expander("🖼️ Company Logo Branding (Embedded on Customer Excel Cover Sheet & PDF)", expanded=(logo_bytes is None)):
                lc1, lc2, lc3 = st.columns([2.2, 1.5, 1.0])
                with lc1:
                    up_logo = st.file_uploader("Upload Company Logo (PNG / JPG)", type=["png", "jpg", "jpeg"], key="logo_uploader")
                    if up_logo is not None:
                        logo_bytes = save_logo_bytes(up_logo.getvalue())
                        st.success("✅ Logo saved! It will appear on your Customer Excel & PDF offers.")
                with lc2:
                    if logo_bytes:
                        st.image(logo_bytes, caption="Active Logo Preview", width=180)
                    else:
                        st.caption("No logo uploaded yet. Exports will use a clean text banner.")
                with lc3:
                    if logo_bytes and st.button("🗑️ Remove Logo"):
                        clear_logo()
                        logo_bytes = None
                        st.rerun()

            c_m1, c_m2, c_m3, c_m4 = st.columns([1.4, 1.2, 0.8, 1.0])
            with c_m1:
                company_name = st.text_input("Your Company Name", value=(loaded_rev.get("company_name") if loaded_rev else "Aryavarta Automation"))
            with c_m2:
                annexure_no = st.text_input("Annexure / Job Number", value=(auto_meta["job_no"] or "6500389"))
            with c_m3:
                suggested_rev = get_next_revision(annexure_no, history_list)
                revision_no = st.number_input("Revision No", min_value=0, max_value=99, value=int(suggested_rev), step=1)
            with c_m4:
                quote_date = st.text_input("Quotation Date", value=datetime.now().strftime("%d-%m-%Y"))

            c_p1, c_p2, c_p3 = st.columns([1.5, 2.0, 1.0])
            with c_p1:
                customer_name = st.text_input("Customer Name", value=auto_meta["customer"])
            with c_p2:
                project_name = st.text_input("Project Name", value=auto_meta["project"])
            with c_p3:
                location_name = st.text_input("Location", value=auto_meta["location"] or "India")

            c_r1, c_r2, c_r3, c_r4 = st.columns(4)
            with c_r1:
                # Key is per-revision so loading a different saved revision never shows a stale profit %
                _pp_key = f"profit_pct_input_{loaded_rev.get('id', 'rev') if loaded_rev else 'new'}"
                if "negotiated_profit_pct" in st.session_state:
                    default_prof = float(st.session_state.pop("negotiated_profit_pct"))
                    st.session_state[_pp_key] = default_prof
                else:
                    default_prof = float(loaded_rev.get("profit_pct", 12.0) if loaded_rev else 12.0)

                if is_manager:
                    _pp_kwargs = {} if _pp_key in st.session_state else {"value": default_prof}
                    profit_pct = st.number_input(
                        "Profit % (Cell L2)",
                        min_value=0.0,
                        max_value=500.0,
                        step=0.5,
                        key=_pp_key,
                        **_pp_kwargs,
                    )
                else:
                    profit_pct = default_prof
                    st.text_input("Profit % (Locked)", value="🔒 Protected", disabled=True)
            with c_r2:
                pf_pct = st.number_input("Packing & Forwarding %", min_value=0.0, max_value=100.0, value=float(loaded_rev.get("pf_pct", 0.0) if loaded_rev else 0.0), step=0.5)
            with c_r3:
                gst_pct = st.number_input("GST %", min_value=0.0, max_value=50.0, value=float(loaded_rev.get("gst_pct", 18.0) if loaded_rev else 18.0), step=1.0)
            with c_r4:
                default_make = st.text_input("Default Make", value=str(loaded_rev.get("default_make", "Reputed") if loaded_rev else "Reputed"))

            with st.expander("📝 Edit Terms & Conditions (Printed on Customer Cover Sheet & PDF)"):
                terms_text = st.text_area("Terms & Conditions", value=str(loaded_rev.get("terms", DEFAULT_TERMS) if loaded_rev else DEFAULT_TERMS), height=130)

            base_df = pd.DataFrame(all_included)
            if combine_dupes and not loaded_rev:
                base_df = (
                    base_df.groupby(["main_material", "sub_material"], sort=False, as_index=False)
                    .agg(
                        qty=("qty", "sum"),
                        purchase_price=("purchase_price", "first"),
                        discount=("discount", "first"),
                        match_status=("match_status", lambda x: " + ".join(dict.fromkeys(x))),
                    )
                )

            # Enrich base_df with Mastersheet pack_size & last_updated
            _m_meta = master_df.copy()
            _m_meta["_k"] = _m_meta["sub_material"].apply(strict_alnum_key)
            _m_meta_map = _m_meta.drop_duplicates("_k").set_index("_k")[["pack_size", "last_updated"]].to_dict(orient="index")
            base_df["pack_size"] = base_df["sub_material"].apply(lambda s: float(_m_meta_map.get(strict_alnum_key(s), {}).get("pack_size", 1.0)))
            base_df["last_updated"] = base_df["sub_material"].apply(lambda s: str(_m_meta_map.get(strict_alnum_key(s), {}).get("last_updated", "")))

            # ========================================================
            # 📦 PACK-SIZE / MOQ & WASTAGE BUFFER CONTROLS
            # ========================================================
            with st.expander("📦 Pack-Size / MOQ Rounding & Category Wastage Buffer", expanded=False):
                st.caption(
                    "Set `pack_size` in Mastersheet only for **per-piece** items bought in boxes/packs (e.g., Lugs = 100/box). "
                    "Leave `pack_size = 1` for items already priced per pack (e.g., Cable Ties / Pack)."
                )
                mc1, mc2, mc3 = st.columns([1.1, 1.2, 1.7])
                with mc1:
                    enable_moq = st.checkbox("Enable Pack-Size / MOQ Rounding", value=False, key="chk_enable_moq")
                with mc2:
                    enable_wastage = st.checkbox("Enable Category Wastage %", value=False, key="chk_enable_wastage")
                with mc3:
                    moq_mode = st.radio(
                        "Buffer Billing Mode:",
                        ["Pass Buffer to Customer QTY", "Internal Purchase Cost Only (Hide from Customer)"],
                        horizontal=True,
                        key="moq_billing_mode",
                    )

                wastage_by_cat = {}
                if enable_wastage:
                    unique_cats = base_df["main_material"].unique().tolist()
                    st.markdown("**Set Wastage % per Main Material Category:**")
                    w_cols = st.columns(min(4, max(1, len(unique_cats))))
                    for idx_c, cat_lbl in enumerate(unique_cats):
                        default_w = 5.0 if any(k in cat_lbl.upper() for k in ("LUG", "FERRULE", "SLEEVE", "TIE")) else 0.0
                        with w_cols[idx_c % len(w_cols)]:
                            wastage_by_cat[cat_lbl] = st.number_input(
                                f"{cat_lbl[:24]}",
                                min_value=0.0,
                                max_value=50.0,
                                value=default_w,
                                step=1.0,
                                key=f"waste_{idx_c}_{strict_alnum_key(cat_lbl)[:12]}",
                            )

                pass_to_cust = moq_mode.startswith("Pass")
                base_df = apply_moq_and_wastage(
                    base_df,
                    wastage_by_cat=wastage_by_cat,
                    enable_wastage=enable_wastage,
                    enable_moq=enable_moq,
                    pass_buffer_to_customer=pass_to_cust,
                )

                buffered_items = base_df[base_df["extra_buffer_qty"] > 0]
                if not buffered_items.empty:
                    st.info(
                        f"📦 **{len(buffered_items)} item(s)** adjusted by MOQ/Wastage "
                        f"(Total extra buffer units: **{buffered_items['extra_buffer_qty'].sum():,.0f}**)."
                    )
                    st.dataframe(
                        buffered_items[["main_material", "sub_material", "bom_qty", "wastage_pct", "pack_size", "packs_needed", "purchase_qty", "qty"]].rename(
                            columns={"bom_qty": "BOM QTY", "wastage_pct": "Wastage %", "pack_size": "Pack/MOQ", "packs_needed": "Packs", "purchase_qty": "Buy QTY", "qty": "Quoted QTY"}
                        ),
                        width="stretch",
                        hide_index=True,
                    )

            st.subheader("📑 Editable Quotation & Live Profit / Loss Analysis")
            st.caption("Edit **QTY**, **Purchase List ₹**, or **Vendor/Customer Discount %** below. Net vendor purchase cost & profit recalculate instantly.")

            edited_items = st.data_editor(
                base_df[["main_material", "sub_material", "qty", "purchase_price", "discount"]],
                width="stretch",
                hide_index=True,
                disabled=["main_material", "sub_material"] if is_manager else ["main_material", "sub_material", "purchase_price", "discount"],
                column_order=["main_material", "sub_material", "qty", "purchase_price", "discount"] if is_manager else ["main_material", "sub_material", "qty", "discount"],
                column_config={
                    "main_material": st.column_config.TextColumn("Main Material"),
                    "sub_material": st.column_config.TextColumn("Sub Material", width="large"),
                    "qty": st.column_config.NumberColumn("QTY", min_value=0.0, format="%.2f"),
                    "purchase_price": st.column_config.NumberColumn("Purchase List ₹", min_value=0.0, format="%.2f"),
                    "discount": st.column_config.NumberColumn("Discount %", min_value=0.0, max_value=100.0, format="%.2f"),
                },
                key="quote_rate_editor",
            )

            # Carry MOQ purchase_qty & rate date forward into commercials
            edited_items["last_updated"] = base_df["last_updated"].values
            edited_items["pack_size"] = base_df["pack_size"].values
            if (st.session_state.get("chk_enable_moq") or st.session_state.get("chk_enable_wastage")) and not st.session_state.get("moq_billing_mode", "Pass").startswith("Pass"):
                edited_items["purchase_qty"] = base_df["purchase_qty"].values
            else:
                edited_items["purchase_qty"] = edited_items["qty"].values

            calc_df, summary = compute_commercials(edited_items, profit_pct=profit_pct, pf_pct=pf_pct, gst_pct=gst_pct)

            if summary["loss_item_count"] > 0:
                st.error(
                    f"🚨 **NEGATIVE MARGIN ALERT:** **{summary['loss_item_count']} item(s)** are selling below actual discounted purchase cost "
                    f"(combined loss: **₹{summary['loss_total_amount']:,.2f}**)."
                )

            if summary["zero_rate_count"] > 0:
                st.warning(f"⚠️ **{summary['zero_rate_count']} item(s)** currently have a **₹0.00 Purchase Price**. Edit them directly in the table above.")

            # ========================================================
            # ⏳ STALE-RATE EXPIRY RADAR
            # ========================================================
            stale_days_limit = st.sidebar.number_input(
                "⏳ Rate Expiry Alert (Days)",
                min_value=7,
                max_value=365,
                value=60,
                step=15,
                help="Flags quoted items whose Mastersheet price is older than this many days.",
            )
            fresh_info = calc_df["last_updated"].apply(lambda d: check_rate_freshness(d, max_age_days=int(stale_days_limit)))
            calc_df["Rate Status"] = [x[0] for x in fresh_info]
            calc_df["_is_stale"] = [x[2] for x in fresh_info]
            stale_df = calc_df[(calc_df["purchase_price"] > 0) & (calc_df["_is_stale"])]

            if not stale_df.empty:
                st.warning(
                    f"⏳ **STALE-RATE RADAR:** **{len(stale_df)} priced item(s)** have rates older than **{int(stale_days_limit)} days** (or undated). "
                    "Verify supplier prices before finalizing this quotation."
                )
                with st.expander(f"🔎 Inspect {len(stale_df)} Stale / Undated Rate Item(s) & Export Vendor RFQ"):
                    stale_cols = ["main_material", "sub_material", "qty", "purchase_price", "discount", "last_updated", "Rate Status"] if is_manager else ["main_material", "sub_material", "qty", "last_updated", "Rate Status"]
                    st.dataframe(stale_df[stale_cols], width="stretch", hide_index=True)
                    sr1, sr2 = st.columns(2)
                    with sr1:
                        st.download_button(
                            "⬇️ Export Stale Items as Vendor RFQ (.xlsx)",
                            data=build_stale_rfq_excel(stale_df if is_manager else stale_df.drop(columns=["purchase_price", "discount"])),
                            file_name=f"Vendor_RFQ_StaleRates_{annexure_no}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            width="stretch",
                        )
                    with sr2:
                        if is_manager and st.button("✅ Mark All Listed Rates Verified Today", width="stretch"):
                            today_str = date.today().strftime("%Y-%m-%d")
                            stale_keys = set(stale_df["sub_material"].apply(strict_alnum_key))
                            upd_m = master_df.copy()
                            upd_m["_k"] = upd_m["sub_material"].apply(strict_alnum_key)
                            upd_m.loc[upd_m["_k"].isin(stale_keys), "last_updated"] = today_str
                            save_mastersheet(upd_m.drop(columns=["_k"]), auto_stamp=False)
                            st.success(f"✅ Marked {len(stale_keys)} item(s) verified on {today_str}!")
                            st.rerun()

            # ========================================================
            # 🎯 REVERSE-BUDGET NEGOTIATION SIMULATOR
            # ========================================================
            with st.expander("🎯 Reverse-Budget Negotiation Simulator (Match Client Target Price)", expanded=False):
                if not is_manager:
                    st.info("🔒 Unlock **Manager Mode** in the sidebar to run Reverse-Budget margin simulations.")
                else:
                    nc1, nc2, nc3 = st.columns([1.4, 1.4, 1.0])
                    with nc1:
                        target_basis = st.radio(
                            "Client Target Price Type:",
                            ["Grand Total (Incl. P&F + GST)", "Basic Material Total (Ex-Works)"],
                            key="neg_target_basis",
                        )
                    with nc2:
                        default_target = float(summary["grand_total_incl_gst"] if target_basis.startswith("Grand") else summary["basic_total"])
                        client_target = st.number_input(
                            "Client Target Price (₹)",
                            min_value=0.0,
                            value=round(default_target, 2),
                            step=1000.0,
                            key="neg_client_target",
                        )
                    with nc3:
                        floor_margin = st.number_input(
                            "Min Floor Margin %",
                            min_value=0.0,
                            max_value=100.0,
                            value=8.0,
                            step=1.0,
                            key="neg_floor_margin",
                        )

                    sim = simulate_reverse_budget(
                        summary=summary,
                        target_value=client_target,
                        target_is_grand=target_basis.startswith("Grand"),
                        floor_margin_pct=floor_margin,
                    )
                    if "error" in sim:
                        st.warning(sim["error"])
                    else:
                        sm1, sm2, sm3, sm4 = st.columns(4)
                        sm1.metric("Required Profit % (L2)", f"{sim['req_profit_pct']:.2f}%")
                        sm2.metric("New Basic Total", f"₹ {sim['target_basic']:,.2f}")
                        sm3.metric("New Net Profit", f"₹ {sim['new_net_profit']:,.2f}")
                        sm4.metric("True Net Margin %", f"{sim['true_margin_pct']:.2f}%")

                        if sim["status"] == "LOSS":
                            st.error(
                                f"🚨 **DO NOT ACCEPT — LOSS DEAL!** Matching ₹{client_target:,.2f} results in a **loss of ₹{abs(sim['new_net_profit']):,.2f}** "
                                f"({sim['true_margin_pct']:.2f}% margin)."
                            )
                        elif sim["status"] == "BELOW_FLOOR":
                            st.warning(
                                f"⚠️ **BELOW FLOOR MARGIN ({floor_margin:g}%):** True margin drops to **{sim['true_margin_pct']:.2f}%** "
                                f"(Profit % L2 = `{sim['req_profit_pct']:.2f}%`). Senior approval advised."
                            )
                        else:
                            st.success(
                                f"✅ **SAFE TO ACCEPT!** True margin stays at **{sim['true_margin_pct']:.2f}%** "
                                f"(Net Profit: **₹{sim['new_net_profit']:,.2f}**)."
                            )

                        if sim["req_profit_pct"] >= 0:
                            if st.button(f"⚡ Apply {sim['req_profit_pct']:.2f}% Profit to Quotation Now", type="primary"):
                                st.session_state["negotiated_profit_pct"] = round(sim["req_profit_pct"], 2)
                                st.rerun()

            k1, k2, k3, k4, k5 = st.columns(5)
            k1.metric("Basic Material Total", f"₹ {summary['basic_total']:,.2f}")
            k2.metric(f"Grand Total (Incl. {gst_pct:g}% GST)", f"₹ {summary['grand_total_incl_gst']:,.2f}")
            if is_manager:
                k3.metric("Net Purchase Cost (After Disc)", f"₹ {summary['total_purchase']:,.2f}")
                k4.metric("True Net Profit", f"₹ {summary['net_profit_total']:,.2f}", delta=f"{summary['overall_margin_pct']:.1f}% margin")
            else:
                k3.metric("Net Purchase Cost", "🔒 Manager Only")
                k4.metric("True Net Profit", "🔒 Manager Only")
            k5.metric("Items with ₹0 Price", summary["zero_rate_count"])

            if is_manager:
                with st.expander("🔎 View Full Profit/Loss Margin Breakdown per Item", expanded=(summary["loss_item_count"] > 0)):
                    view_cols = [
                        "Loss Alert",
                        "Rate Status",
                        "main_material",
                        "sub_material",
                        "qty",
                        "purchase_price",
                        "discount",
                        "Net Purchase Unit",
                        "Total Purchase",
                        "Amnt",
                        "Net Unit Rate",
                        "Total Amnt",
                        "Net Profit",
                        "Margin %",
                    ]
                    st.dataframe(
                        calc_df[view_cols].rename(
                            columns={
                                "purchase_price": "Vendor List ₹",
                                "discount": "Discount %",
                                "Net Purchase Unit": "Actual Vendor Unit ₹",
                                "Total Purchase": "Actual Vendor Total ₹",
                                "Amnt": "Quoted List ₹",
                                "Net Unit Rate": "Cust Net Unit ₹",
                                "Total Amnt": "Cust Total Amnt ₹",
                            }
                        ),
                        width="stretch",
                        hide_index=True,
                    )

            act1, act2 = st.columns(2)
            with act1:
                if is_manager and st.button("💾 Sync Edited Purchase Prices & Discounts Back to Mastersheet", width="stretch"):
                    updated_master = master_df.copy()
                    updated_master["_k"] = updated_master["sub_material"].apply(strict_alnum_key)
                    for _, er in edited_items.iterrows():
                        ek = strict_alnum_key(er["sub_material"])
                        mask = updated_master["_k"] == ek
                        if mask.any():
                            updated_master.loc[mask, "purchase_price"] = float(er["purchase_price"])
                            updated_master.loc[mask, "discount"] = float(er["discount"])
                    save_mastersheet(updated_master.drop(columns=["_k"]))
                    st.success("✅ Mastersheet updated with edited rates!")
                    st.rerun()

            quote_meta = {
                "company_name": company_name.strip(),
                "annexure_no": annexure_no.strip(),
                "revision": int(revision_no),
                "quote_date": quote_date.strip(),
                "customer": customer_name.strip(),
                "project": project_name.strip(),
                "location": location_name.strip(),
                "terms": terms_text,
            }

            with act2:
                mgr_approved = st.checkbox("✅ Mark as Manager Approved", value=False, disabled=(not is_manager))
                if st.button(f"📌 Save to Quotation History as Rev {int(revision_no)}", type="primary", width="stretch"):
                    hist = load_history()
                    snapshot = {
                        "id": f"{quote_meta['annexure_no']}_Rev{quote_meta['revision']}_{datetime.now().strftime('%Y%m%d%H%M%S')}",
                        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                        "company_name": quote_meta["company_name"],
                        "annexure_no": quote_meta["annexure_no"],
                        "revision": quote_meta["revision"],
                        "quote_date": quote_meta["quote_date"],
                        "customer": quote_meta["customer"],
                        "project": quote_meta["project"],
                        "location": quote_meta["location"],
                        "profit_pct": float(profit_pct),
                        "pf_pct": float(pf_pct),
                        "gst_pct": float(gst_pct),
                        "default_make": default_make,
                        "terms": terms_text,
                        "basic_total": summary["basic_total"],
                        "grand_total": summary["grand_total_incl_gst"],
                        "net_profit": summary["net_profit_total"],
                        "item_count": len(edited_items),
                        "items": edited_items.to_dict(orient="records"),
                        "manager_approved": bool(mgr_approved and is_manager),
                        "approved_by": st.session_state.get("approver_name", "") if (mgr_approved and is_manager) else "",
                        "approved_at": datetime.now().strftime("%Y-%m-%d %H:%M") if (mgr_approved and is_manager) else "",
                    }
                    hist.insert(0, snapshot)
                    save_history(hist)
                    log_audit_event("Quotation", "APPROVED_SAVED" if (mgr_approved and is_manager) else "SAVED", f"Annexure {quote_meta['annexure_no']} Rev {quote_meta['revision']}", "-", f"Grand=₹{summary['grand_total_incl_gst']:,.2f} | Profit={profit_pct:g}%", f"Customer: {quote_meta['customer']}")
                    st.success(f"✅ Saved `Annexure {quote_meta['annexure_no']} (Rev {quote_meta['revision']})` to Quotation History!")
                    st.rerun()

            audit_records = [
                {
                    "BOM Main Material": r.get("bom_main", r.get("main_material", "")),
                    "BOM Sub Material": r.get("bom_sub", r.get("sub_material", "")),
                    "QTY": r.get("qty", 0),
                    "Source": r.get("source", "History Revision"),
                    "Matched Mastersheet Item": r.get("sub_material", ""),
                    "Status": r.get("match_status", "Loaded from History"),
                }
                for r in all_included
            ] + excluded_rows
            audit_df = pd.DataFrame(audit_records)

            # ========================================================
            # 🛡️ AUTOMATED BOM ENGINEERING SANITY AUDIT
            # ========================================================
            audit_source_df = bom_combined if (not loaded_rev and "bom_combined" in locals()) else edited_items
            sanity_df = run_bom_sanity_audit(audit_source_df, calc_df=calc_df, excluded_count=len(excluded_rows))
            high_issues = int((sanity_df["Severity"] == "🔴 High").sum()) if not sanity_df.empty else 0

            with st.expander(
                f"🛡️ Automated BOM Engineering Sanity Audit ({len(sanity_df)} flag(s) | {high_issues} High Priority)",
                expanded=(high_issues > 0),
            ):
                if sanity_df.empty:
                    st.success("✅ **All Engineering & Commercial Sanity Checks Passed!** No missing companion accessories, outlier quantities, or ₹0 pricing gaps detected.")
                else:
                    if high_issues > 0:
                        st.error(f"🚨 Found **{high_issues} High-Priority issue(s)** to resolve before sending this quotation.")
                    else:
                        st.info(f"ℹ️ Found **{len(sanity_df)} advisory warning(s)** to double-check.")
                    st.dataframe(sanity_df, width="stretch", hide_index=True)

            # ========================================================
            # 🏭 LIVE STORE STOCK CHECK (IN-STOCK VS. TO-BUY SPLIT)
            # ========================================================
            split_df, stock_sum = compute_stock_split(calc_df, store_stock_df)
            with st.expander(
                f"🏭 Live Store Stock Check (🟢 {stock_sum['full_stock_items']} Full | 🟡 {stock_sum['partial_stock_items']} Partial | 🔴 {stock_sum['buy_full_items']} Buy)",
                expanded=False,
            ):
                if store_stock_df.empty:
                    st.info("No store inventory entered yet. Add your stock quantities in the **🏭 Store Stock** tab to split In-Stock vs. To-Buy automatically.")
                else:
                    sk1, sk2, sk3, sk4 = st.columns(4)
                    sk1.metric("🟢 Ready in Store", stock_sum["full_stock_items"])
                    sk2.metric("🟡 Partial Stock", stock_sum["partial_stock_items"])
                    sk3.metric("🔴 Need to Purchase", stock_sum["buy_full_items"])
                    if is_manager:
                        sk4.metric("💰 Cash Saved by Store Stock", f"₹ {stock_sum['total_cash_saved']:,.2f}", delta=f"Fresh Buy: ₹{stock_sum['total_fresh_buy']:,.2f}", delta_color="off")
                    else:
                        sk4.metric("Cash Saved", "🔒 Manager Only")

                    disp_cols = list(split_df.columns) if is_manager else [c for c in split_df.columns if c not in ("Net Purchase Unit", "Cash Saved (Store)", "Fresh Buy Cost")]
                    st.dataframe(split_df[disp_cols], width="stretch", hide_index=True)

                    sc1, sc2 = st.columns(2)
                    with sc1:
                        st.download_button(
                            "⬇️ Download Store Issue Slip & Purchase Indent (.xlsx)",
                            data=build_stock_split_excel(split_df, quote_meta),
                            file_name=f"Stock_Split_{quote_meta['annexure_no']}_Rev{int(revision_no)}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            width="stretch",
                        )
                    with sc2:
                        if is_manager and (split_df["Issue from Store"].sum() > 0):
                            if st.button("📦 Confirm Order & Deduct Issued Qty from Live Store Stock", width="stretch"):
                                upd_st = store_stock_df.copy()
                                upd_st["_k"] = upd_st["sub_material"].apply(strict_alnum_key)
                                today_str = date.today().strftime("%Y-%m-%d")
                                for _, sr in split_df[split_df["Issue from Store"] > 0].iterrows():
                                    sk = strict_alnum_key(sr["Sub Material"])
                                    mask = upd_st["_k"] == sk
                                    if mask.any():
                                        idx0 = upd_st[mask].index[0]
                                        upd_st.at[idx0, "available_qty"] = max(0.0, float(upd_st.at[idx0, "available_qty"]) - float(sr["Issue from Store"]))
                                        upd_st.at[idx0, "last_updated"] = today_str
                                save_store_stock(upd_st.drop(columns=["_k"]))
                                log_audit_event("Store_Stock", "STOCK_DEDUCTED", f"Annexure {quote_meta['annexure_no']} Rev {int(revision_no)}", "-", f"Issued {int((split_df['Issue from Store'] > 0).sum())} item(s)", f"Cash Saved: ₹{stock_sum['total_cash_saved']:,.2f}")
                                st.success("✅ Deducted issued quantities from Live Store Stock!")
                                st.rerun()

            st.markdown("### 📥 Download Quotations")
            customer_xl = build_customer_quotation_excel(calc_df, quote_meta, summary, default_make, logo_bytes=logo_bytes)

            d1, d2, d3 = st.columns(3)
            with d1:
                if is_manager:
                    st.download_button(
                        label=f"⬇️ Internal Costing Excel (Rev {int(revision_no)})",
                        data=build_internal_quotation_excel(calc_df, quote_meta, summary, profit_pct, default_make, audit_df),
                        file_name=f"quotation_{quote_meta['annexure_no']}_Rev{int(revision_no)}_INTERNAL.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        width="stretch",
                    )
                else:
                    st.info("🔒 Unlock Manager Mode to download Internal Costing Excel.")
            with d2:
                st.download_button(
                    label="⬇️ Customer Excel (Branded + GST)",
                    data=customer_xl,
                    file_name=f"quotation_{quote_meta['annexure_no']}_Rev{int(revision_no)}_CUSTOMER.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                )
            with d3:
                if HAS_FPDF:
                    customer_pdf = build_customer_pdf(calc_df, quote_meta, summary, default_make, logo_bytes=logo_bytes)
                    st.download_button(
                        label="⬇️ Customer PDF Offer (Branded + GST)",
                        data=customer_pdf,
                        file_name=f"quotation_{quote_meta['annexure_no']}_Rev{int(revision_no)}_CUSTOMER.pdf",
                        mime="application/pdf",
                        width="stretch",
                    )
                else:
                    st.info("Run `pip install fpdf2` to enable Customer PDF export.")

            with st.expander("📲 1-Click WhatsApp & Email Summary Draft"):
                sh1, sh2 = st.columns(2)
                with sh1:
                    wa_phone = st.text_input("Client WhatsApp Number (with country code, e.g. 9198XXXXXXXX)", key="wa_phone_in")
                with sh2:
                    client_email = st.text_input("Client Email Address", placeholder="buyer@client.com", key="client_email_in")

                draft_msg = build_share_summary_text(quote_meta, summary, len(edited_items))
                st.code(draft_msg, language=None)

                clean_phone = re.sub(r"\D", "", wa_phone)
                wa_url = f"https://wa.me/{clean_phone}?text={quote(draft_msg)}" if clean_phone else f"https://wa.me/?text={quote(draft_msg)}"
                email_subj = f"Quotation {quote_meta['annexure_no']} (Rev {quote_meta['revision']}) - {quote_meta.get('project') or 'Sundry Items'}"
                mailto_url = f"mailto:{client_email.strip()}?subject={quote(email_subj)}&body={quote(draft_msg.replace('*', ''))}"

                b_wa, b_em = st.columns(2)
                with b_wa:
                    st.link_button("💬 Open in WhatsApp", wa_url, width="stretch")
                with b_em:
                    st.link_button("📧 Open in Email Client", mailto_url, width="stretch")


# ============================================================
# TAB 2: MASTERSHEET DATABASE
# ============================================================
with tab_master:
    if not is_manager:
        st.warning("🔒 Mastersheet Rate Database is locked. Unlock Manager Mode in the left sidebar to view or edit purchase prices.")
    else:
        st.subheader("🗄️ Mastersheet Rate & Discount Database")
        st.caption(f"Total items: **{len(master_df)}** across **{master_df['main_material'].nunique()}** Main Material groups.")

        m_tab_edit, m_tab_add, m_tab_io = st.tabs(["✏️ View, Edit & Delete", "➕ Add New Item", "📤 Import / Export Backup"])

        with m_tab_edit:
            search_q = st.text_input("🔎 Quick Search (clear search to edit/delete rows):", placeholder="Type e.g. M20, LUGS, CABLE TIE...")
            if search_q.strip():
                mask = (
                    master_df["main_material"].str.contains(search_q, case=False, na=False)
                    | master_df["sub_material"].str.contains(search_q, case=False, na=False)
                )
                st.info(f"Showing {mask.sum()} matching item(s). Clear the search box to edit or delete rows.")
                st.dataframe(master_df[mask], width="stretch", hide_index=True)
            else:
                edited_df = st.data_editor(
                    master_df,
                    num_rows="dynamic",
                    width="stretch",
                    key="master_editor",
                    column_config={
                        "main_material": st.column_config.TextColumn("Main Material", required=True),
                        "sub_material": st.column_config.TextColumn("Sub Material", required=True, width="large"),
                        "purchase_price": st.column_config.NumberColumn("Purchase List Price", min_value=0.0, format="%.2f"),
                        "discount": st.column_config.NumberColumn("Discount (%)", min_value=0.0, max_value=100.0, format="%.2f"),
                        "pack_size": st.column_config.NumberColumn("Pack / MOQ", min_value=1.0, step=1.0, format="%.0f", help="1 = sold individually or already priced per pack; 100 = sold per box of 100 pcs"),
                        "last_updated": st.column_config.TextColumn("Rate Updated (YYYY-MM-DD)", help="Auto-stamped whenever Purchase Price or Discount changes"),
                    },
                )
                if st.button("💾 Save All Changes to Mastersheet", type="primary"):
                    save_mastersheet(edited_df)
                    st.success("✅ Mastersheet saved successfully!")
                    st.rerun()

        with m_tab_add:
            existing_mains = sorted([m for m in master_df["main_material"].unique().tolist() if m])
            with st.form("add_item_form", clear_on_submit=True):
                c1, c2 = st.columns(2)
                with c1:
                    chosen_main = st.selectbox("Select Existing Main Material", options=["-- Create New Main Material --"] + existing_mains)
                with c2:
                    new_main_text = st.text_input("Or Type New Main Material Name")
                new_sub = st.text_input("Sub Material Description *")
                c3, c4 = st.columns(2)
                with c3:
                    new_price = st.number_input("Purchase List Price", min_value=0.0, value=0.0, step=1.0)
                with c4:
                    new_disc = st.number_input("Discount (%)", min_value=0.0, max_value=100.0, value=0.0, step=1.0)
                new_pack = st.number_input("Pack Size / MOQ (1 = Single/Per-Pack)", min_value=1.0, value=1.0, step=1.0)
                if st.form_submit_button("➕ Add to Mastersheet", type="primary"):
                    final_main = new_main_text.strip() if new_main_text.strip() else ("" if chosen_main.startswith("--") else chosen_main)
                    if not final_main or not new_sub.strip():
                        st.error("Please provide both a **Main Material** and a **Sub Material**.")
                    else:
                        new_row = pd.DataFrame([{"main_material": final_main, "sub_material": new_sub.strip(), "purchase_price": float(new_price), "discount": float(new_disc), "pack_size": float(new_pack), "last_updated": date.today().strftime("%Y-%m-%d")}])
                        save_mastersheet(pd.concat([master_df, new_row], ignore_index=True))
                        st.success(f"✅ Added `{new_sub.strip()}` under `{final_main}`!")
                        st.rerun()

        with m_tab_io:
            up_master = st.file_uploader("Upload Mastersheet File (CSV / Excel)", type=["csv", "xlsx", "xls"], key="master_upload")
            import_mode = st.radio("Import Mode:", ["Merge (Add new & update existing)", "Replace Entire Mastersheet"], horizontal=True)
            if up_master and st.button("📥 Import Mastersheet Now", type="primary"):
                try:
                    in_df = pd.read_csv(up_master, encoding="utf-8-sig") if up_master.name.lower().endswith(".csv") else pd.read_excel(up_master)
                    in_df = clean_master_df(in_df)
                    if import_mode.startswith("Replace"):
                        save_mastersheet(in_df)
                        st.success(f"✅ Replaced Mastersheet with {len(in_df)} items!")
                    else:
                        combined = pd.concat([master_df, in_df], ignore_index=True)
                        combined["_k"] = combined["sub_material"].apply(strict_alnum_key)
                        combined = combined.drop_duplicates(subset=["_k"], keep="last").drop(columns=["_k"])
                        save_mastersheet(combined)
                        st.success(f"✅ Merged! Mastersheet now has {len(combined)} items.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Import failed: {e}")

            st.divider()
            e1, e2 = st.columns(2)
            with e1:
                st.download_button("⬇️ Export CSV Backup", data=master_df.to_csv(index=False).encode("utf-8-sig"), file_name="mastersheet_backup.csv", mime="text/csv", width="stretch")
            with e2:
                xl_buf = io.BytesIO()
                with pd.ExcelWriter(xl_buf, engine="openpyxl") as writer:
                    master_df.to_excel(writer, index=False, sheet_name="Mastersheet")
                xl_buf.seek(0)
                st.download_button("⬇️ Export Excel Backup", data=xl_buf, file_name="mastersheet_backup.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")


# ============================================================
# TAB 3: AUTO-LEARNING ALIAS MEMORY
# ============================================================
with tab_alias:
    st.subheader("🧠 Auto-Learning Alias Memory")
    st.caption("Learned mappings auto-match future BOMs using your live Mastersheet rates.")

    if alias_df.empty:
        st.info("No learned aliases saved yet. Approve close matches in **Generate Quotation** and click **Remember Approved Matches** to start building memory.")
    else:
        edited_alias = st.data_editor(
            alias_df[["bom_sample_name", "master_sub_material", "created_at"]],
            num_rows="dynamic",
            width="stretch",
            disabled=["created_at"],
            column_config={
                "bom_sample_name": st.column_config.TextColumn("BOM Item Name", width="large"),
                "master_sub_material": st.column_config.TextColumn("Mapped Mastersheet Item", width="large"),
                "created_at": st.column_config.TextColumn("Learned On"),
            },
            key="alias_editor",
        )
        a1, a2 = st.columns([1.2, 1.2])
        with a1:
            if st.button("💾 Save Alias Edits / Deletions", type="primary"):
                rebuilt = edited_alias.copy()
                rebuilt["bom_strict_key"] = rebuilt["bom_sample_name"].apply(strict_alnum_key)
                rebuilt["master_strict_key"] = rebuilt["master_sub_material"].apply(strict_alnum_key)
                save_aliases(rebuilt[ALIAS_COLS])
                st.success("✅ Alias Memory updated!")
                st.rerun()
        with a2:
            st.download_button("⬇️ Export Alias Memory CSV", data=alias_df.to_csv(index=False).encode("utf-8-sig"), file_name="alias_memory.csv", mime="text/csv")


# ============================================================
# TAB 4: QUOTATION HISTORY & REV-VS-REV COMPARISON VIEW
# ============================================================
with tab_history:
    st.subheader("📜 Quotation History, Revisions & Side-by-Side Comparison")
    if not history_list:
        st.info("No quotations saved yet. Generate a quotation in Tab 1 and click **Save to Quotation History**.")
    else:
        sub_hist, sub_comp = st.tabs(["📂 Saved Revisions", "⚖️ Compare Two Revisions (Rev A vs Rev B)"])

        with sub_hist:
            h_search = st.text_input("🔎 Filter by Annexure/Job No, Customer, or Project:")
            filtered_hist = [
                h for h in history_list
                if not h_search.strip()
                or h_search.lower() in str(h.get("annexure_no", "")).lower()
                or h_search.lower() in str(h.get("customer", "")).lower()
                or h_search.lower() in str(h.get("project", "")).lower()
            ]

            summary_table = pd.DataFrame(
                [
                    {
                        "Annexure / Job": h.get("annexure_no", ""),
                        "Revision": f"Rev {h.get('revision', 0)}",
                        "Saved On": h.get("created_at", ""),
                        "Customer": h.get("customer", ""),
                        "Project": h.get("project", ""),
                        "Items": h.get("item_count", len(h.get("items", []))),
                        "Basic Total (₹)": round(float(h.get("basic_total", 0.0)), 2),
                        "Grand Total Incl. GST (₹)": round(float(h.get("grand_total", 0.0)), 2),
                    }
                    for h in filtered_hist
                ]
            )
            st.dataframe(summary_table, width="stretch", hide_index=True)

            if filtered_hist:
                h_labels = [
                    f"Annexure {h['annexure_no']} (Rev {h['revision']}) — {h.get('customer', 'N/A')} | ₹{float(h.get('grand_total', 0)):,.2f} [{h.get('created_at', '')}]"
                    for h in filtered_hist
                ]
                sel_h_idx = st.selectbox("Select Saved Quotation:", options=range(len(h_labels)), format_func=lambda i: h_labels[i])
                chosen_h = filtered_hist[sel_h_idx]

                h_items_df = pd.DataFrame(chosen_h.get("items", []))
                h_calc, h_sum = compute_commercials(h_items_df, float(chosen_h.get("profit_pct", 12)), float(chosen_h.get("pf_pct", 0)), float(chosen_h.get("gst_pct", 18)))
                h_meta = {
                    "company_name": chosen_h.get("company_name", "Quotation"),
                    "annexure_no": chosen_h.get("annexure_no", ""),
                    "revision": chosen_h.get("revision", 0),
                    "quote_date": chosen_h.get("quote_date", ""),
                    "customer": chosen_h.get("customer", ""),
                    "project": chosen_h.get("project", ""),
                    "location": chosen_h.get("location", ""),
                    "terms": chosen_h.get("terms", DEFAULT_TERMS),
                }

                hc1, hc2, hc3, hc4, hc5 = st.columns(5)
                with hc1:
                    if st.button("📂 Load to Revise", type="primary", width="stretch"):
                        st.session_state["loaded_history_quote"] = chosen_h
                        st.success("Loaded! Switch to **🚀 Generate Quotation** to edit & save next Rev.")
                with hc2:
                    if is_manager:
                        st.download_button(
                            "⬇️ Internal Excel",
                            data=build_internal_quotation_excel(h_calc, h_meta, h_sum, float(chosen_h.get("profit_pct", 12)), chosen_h.get("default_make", "Reputed")),
                            file_name=f"quotation_{h_meta['annexure_no']}_Rev{h_meta['revision']}_INTERNAL.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            width="stretch",
                        )
                    else:
                        st.caption("🔒 Internal Excel")
                with hc3:
                    st.download_button(
                        "⬇️ Customer Excel",
                        data=build_customer_quotation_excel(h_calc, h_meta, h_sum, chosen_h.get("default_make", "Reputed"), logo_bytes=logo_bytes),
                        file_name=f"quotation_{h_meta['annexure_no']}_Rev{h_meta['revision']}_CUSTOMER.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                    )
                with hc4:
                    if HAS_FPDF:
                        st.download_button(
                            "⬇️ Customer PDF",
                            data=build_customer_pdf(h_calc, h_meta, h_sum, chosen_h.get("default_make", "Reputed"), logo_bytes=logo_bytes),
                            file_name=f"quotation_{h_meta['annexure_no']}_Rev{h_meta['revision']}_CUSTOMER.pdf",
                            mime="application/pdf",
                            width="stretch",
                        )
                with hc5:
                    if is_manager and st.button("🗑️ Delete", width="stretch"):
                        log_audit_event("Quotation_History", "DELETED", f"Annexure {chosen_h.get('annexure_no')} Rev {chosen_h.get('revision')}", f"Grand=₹{float(chosen_h.get('grand_total', 0)):,.2f}", "REMOVED", f"Customer: {chosen_h.get('customer', '')}")
                        new_hist = [h for h in history_list if h.get("id") != chosen_h.get("id")]
                        save_history(new_hist)
                        st.success("Deleted snapshot.")
                        st.rerun()

        with sub_comp:
            if len(history_list) < 2:
                st.info("Save at least **2 quotations / revisions** (e.g., `Rev 0` and `Rev 1`) in History to compare them side-by-side.")
            else:
                comp_labels = [
                    f"Annexure {h['annexure_no']} (Rev {h['revision']}) — {h.get('customer', 'N/A')} | ₹{float(h.get('grand_total', 0)):,.2f} [{h.get('created_at', '')}]"
                    for h in history_list
                ]
                cc1, cc2 = st.columns(2)
                with cc1:
                    idx_a = st.selectbox("Baseline Revision (Old / Rev A):", options=range(len(comp_labels)), index=min(1, len(comp_labels) - 1), format_func=lambda i: comp_labels[i], key="comp_rev_a")
                with cc2:
                    idx_b = st.selectbox("Revised Quote (New / Rev B):", options=range(len(comp_labels)), index=0, format_func=lambda i: comp_labels[i], key="comp_rev_b")

                diff_df, comp_meta = compare_revisions(history_list[idx_a], history_list[idx_b])

                cm1, cm2, cm3, cm4, cm5 = st.columns(5)
                cm1.metric("Baseline Grand Total", f"₹ {comp_meta['sum_a']['grand_total_incl_gst']:,.2f}")
                cm2.metric("Revised Grand Total", f"₹ {comp_meta['sum_b']['grand_total_incl_gst']:,.2f}", delta=f"₹ {comp_meta['grand_delta']:+,.2f} ({comp_meta['pct_delta']:+.1f}%)")
                cm3.metric("🟢 Added Items", comp_meta["counts"]["Added"])
                cm4.metric("🔴 Removed Items", comp_meta["counts"]["Removed"])
                cm5.metric("🟡 Modified Items", comp_meta["counts"]["Modified"])

                only_changed = st.checkbox("Show only changed items (hide Unchanged rows)", value=False)
                display_diff = diff_df[diff_df["Status"] != "Unchanged"] if only_changed else diff_df
                st.dataframe(display_diff, width="stretch", hide_index=True)

                ex1, ex2 = st.columns(2)
                fname_base = f"Comparison_{history_list[idx_a]['annexure_no']}_Rev{history_list[idx_a]['revision']}_vs_Rev{history_list[idx_b]['revision']}"
                with ex1:
                    st.download_button(
                        "⬇️ Download Comparison Report (Excel .xlsx)",
                        data=build_comparison_excel(display_diff, comp_meta),
                        file_name=f"{fname_base}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        width="stretch",
                    )
                with ex2:
                    if HAS_FPDF:
                        st.download_button(
                            "⬇️ Download Comparison Report (PDF)",
                            data=build_comparison_pdf(display_diff, comp_meta, logo_bytes=logo_bytes),
                            file_name=f"{fname_base}.pdf",
                            mime="application/pdf",
                            width="stretch",
                        )


# ============================================================
# TAB 5: CLOUD SYNC & 1-CLICK STREAMLIT SECRETS TOML GENERATOR
# ============================================================
with tab_cloud:
    if not is_manager:
        st.warning("🔒 Cloud Sync & Secrets are locked. Unlock Manager Mode in the left sidebar.")
    else:
        st.subheader("☁️ Live Google Sheets Sync & Streamlit Cloud Secrets Helper")

        if not HAS_GSPREAD:
            st.warning("Install Google Sheets libraries first: `pip install gspread google-auth`")

        cfg = load_cloud_config()
        if cfg.get("source") == "streamlit_secrets":
            st.success("✅ **Active on Streamlit Cloud:** Connected securely via `st.secrets` (Google Sheets Auto-Sync is ON).")
        else:
            st.markdown("#### Step 1: Connect Your Google Sheet")
            gs_url = st.text_input("Google Sheet URL", value=cfg.get("gsheet_url", ""), placeholder="https://docs.google.com/spreadsheets/d/.../edit")
            sa_file = st.file_uploader("Upload Google Service Account JSON Key", type=["json"], key="sa_uploader")
            auto_sync_chk = st.checkbox("Auto-push changes to Google Sheets on every Save (Local PC)", value=bool(cfg.get("auto_sync", False)))

            sa_data = cfg.get("service_account")
            if sa_file is not None:
                try:
                    sa_data = json.load(sa_file)
                    st.success(f"✅ JSON Key Loaded! Share your Google Sheet as **Editor** with: `{sa_data.get('client_email', '')}`")
                except Exception as e:
                    st.error(f"Invalid JSON file: {e}")

            c_save, c_toml = st.columns(2)
            with c_save:
                if st.button("💾 Save Connection Locally", type="primary", width="stretch"):
                    if not gs_url.strip() or not sa_data:
                        st.error("Please provide both the Google Sheet URL and Service Account JSON key.")
                    else:
                        save_cloud_config({"enabled": True, "auto_sync": auto_sync_chk, "gsheet_url": gs_url.strip(), "service_account": sa_data})
                        st.success("✅ Saved locally! You can now Push/Pull below.")
                        st.rerun()

            with c_toml:
                if st.button("🛠️ Generate Streamlit Cloud Secrets TOML", width="stretch"):
                    if not gs_url.strip() or not sa_data:
                        st.error("Paste your Google Sheet URL and upload your JSON key first.")
                    else:
                        st.session_state["generated_toml"] = generate_streamlit_toml(gs_url.strip(), sa_data)

            if st.session_state.get("generated_toml"):
                st.markdown("#### 📋 Copy & Paste Into Streamlit Cloud (`App Settings → Secrets`)")
                st.caption("Click the copy icon in the top-right corner of the box below, then paste directly into Streamlit Community Cloud → Settings → Secrets → Save.")
                st.code(st.session_state["generated_toml"], language="toml")

        st.divider()
        st.markdown("#### Manual Sync Controls")
        s1, s2, s3 = st.columns(3)
        with s1:
            if st.button("⬆️ Push Local Data → Google Sheet", width="stretch"):
                try:
                    cfg_now = load_cloud_config()
                    push_df_to_gsheet(load_mastersheet(), "Mastersheet", cfg_now)
                    push_df_to_gsheet(load_aliases(), "Alias_Memory", cfg_now)
                    push_history_to_gsheet(load_history(), cfg_now)
                    push_df_to_gsheet(load_store_stock(), "Store_Stock", cfg_now)
                    st.success("✅ Pushed Mastersheet, Alias Memory, and Quotation History to Google Sheets!")
                except Exception as e:
                    st.error(f"Push failed: {e}")
        with s2:
            if st.button("⬇️ Pull Google Sheet → Local App", width="stretch"):
                try:
                    cfg_now = load_cloud_config()
                    m_cloud = pull_df_from_gsheet("Mastersheet", MASTER_COLS, cfg_now)
                    if not m_cloud.empty:
                        save_mastersheet(m_cloud, sync_cloud=False)
                    a_cloud = pull_df_from_gsheet("Alias_Memory", ALIAS_COLS, cfg_now)
                    if not a_cloud.empty:
                        save_aliases(a_cloud, sync_cloud=False)
                    h_cloud = pull_history_from_gsheet(cfg_now)
                    if h_cloud:
                        save_history(h_cloud, sync_cloud=False)
                    s_cloud = pull_df_from_gsheet("Store_Stock", STOCK_COLS, cfg_now)
                    if not s_cloud.empty:
                        save_store_stock(s_cloud, sync_cloud=False)
                    st.success("✅ Pulled latest live data from Google Sheets!")
                    st.rerun()
                except Exception as e:
                    st.error(f"Pull failed: {e}")
        with s3:
            if st.button("🔌 Disconnect Cloud (Stay Offline)", width="stretch"):
                if os.path.exists(CLOUD_CFG_FILE):
                    os.remove(CLOUD_CFG_FILE)
                st.info("Switched back to local offline mode.")
                st.rerun()


# ============================================================
# TAB 6: BOM VS. QUOTATION ANALYTICS DASHBOARD
# ============================================================
with tab_analytics:
    render_analytics_dashboard(history_list, is_manager=is_manager)


# ============================================================
# TAB 7: LIVE STORE STOCK INVENTORY MANAGER
# ============================================================
with tab_stock:
    st.subheader("🏭 Live Store Stock Database (In-Stock Inventory)")
    st.caption("Maintain available store quantities & bin locations. Automatically cross-checked against every uploaded BOM in Tab 1.")

    if st.button("📥 Seed Empty Stock List from Mastersheet Items", disabled=(not is_manager)):
        existing_keys = set(store_stock_df["sub_material"].apply(strict_alnum_key)) if not store_stock_df.empty else set()
        new_rows = [
            {"main_material": r["main_material"], "sub_material": r["sub_material"], "available_qty": 0.0, "bin_location": "", "last_updated": date.today().strftime("%Y-%m-%d")}
            for _, r in master_df.iterrows()
            if strict_alnum_key(r["sub_material"]) not in existing_keys
        ]
        if new_rows:
            save_store_stock(pd.concat([store_stock_df, pd.DataFrame(new_rows)], ignore_index=True))
            st.success(f"✅ Added {len(new_rows)} Mastersheet item(s) to Store Stock with Qty 0. Update counts below!")
            st.rerun()
        else:
            st.info("All Mastersheet items are already present in Store Stock.")

    st_search = st.text_input("🔎 Filter Stock by Material or Bin:", key="stock_search_in")
    if st_search.strip():
        s_mask = (
            store_stock_df["main_material"].str.contains(st_search, case=False, na=False)
            | store_stock_df["sub_material"].str.contains(st_search, case=False, na=False)
            | store_stock_df["bin_location"].str.contains(st_search, case=False, na=False)
        )
        st.dataframe(store_stock_df[s_mask], width="stretch", hide_index=True)
    else:
        edited_stock = st.data_editor(
            store_stock_df,
            num_rows="dynamic",
            width="stretch",
            key="stock_data_editor",
            column_config={
                "main_material": st.column_config.TextColumn("Main Material", required=True),
                "sub_material": st.column_config.TextColumn("Sub Material", required=True, width="large"),
                "available_qty": st.column_config.NumberColumn("Available Stock QTY", min_value=0.0, format="%.2f"),
                "bin_location": st.column_config.TextColumn("Bin / Rack"),
                "last_updated": st.column_config.TextColumn("Updated Date"),
            },
        )
        if st.button("💾 Save Store Stock Changes", type="primary"):
            save_store_stock(edited_stock)
            st.success("✅ Store Stock saved and synced!")
            st.rerun()

    up_st = st.file_uploader("Bulk Import Store Stock (CSV / Excel with sub_material & available_qty)", type=["csv", "xlsx", "xls"], key="stock_bulk_up")
    if up_st and st.button("📤 Import Stock Sheet"):
        try:
            in_st = pd.read_csv(up_st, encoding="utf-8-sig") if up_st.name.lower().endswith(".csv") else pd.read_excel(up_st)
            save_store_stock(clean_stock_df(in_st))
            st.success("✅ Store Stock imported successfully!")
            st.rerun()
        except Exception as e:
            st.error(f"Import failed: {e}")


# ============================================================
# TAB 8: POST-ORDER EXECUTION & IMMUTABLE AUDIT LOG
# ============================================================
with tab_exec:
    sub_var, sub_disp, sub_audit = st.tabs(
        [
            "📉 Purchase Variance Auditor",
            "🚚 Dispatch Pack & QR Labels",
            "🕵️ Immutable Audit Log",
        ]
    )

    # --------------------------------------------------------
    # SUB-TAB 1: QUOTED VS. ACTUAL PURCHASE VARIANCE AUDITOR
    # --------------------------------------------------------
    with sub_var:
        st.subheader("📉 Quoted vs. Actual Purchase Variance Auditor")
        if not is_manager:
            st.warning("🔒 Unlock **Manager Mode** in the left sidebar to audit vendor invoices and realized project profits.")
        elif not history_list:
            st.info("Save at least one quotation in **History** first to compare quoted vs. actual supplier bills.")
        else:
            v_labels = [
                f"Annexure {h['annexure_no']} (Rev {h['revision']}) — {h.get('customer', 'N/A')} | Basic ₹{float(h.get('basic_total', 0)):,.2f}"
                for h in history_list
            ]
            v_idx = st.selectbox("Select Saved Quotation to Audit:", options=range(len(v_labels)), format_func=lambda i: v_labels[i], key="var_quote_sel")
            q_snap = history_list[v_idx]
            q_items = pd.DataFrame(q_snap.get("items", []))
            q_calc, q_sum = compute_commercials(
                q_items, float(q_snap.get("profit_pct", 12)), float(q_snap.get("pf_pct", 0)), float(q_snap.get("gst_pct", 18))
            )

            up_invs = st.file_uploader(
                "Upload Supplier Invoice File(s) (Excel / CSV) — or edit actual paid rates manually below:",
                type=["xlsx", "xlsm", "xls", "csv", "tsv"],
                accept_multiple_files=True,
                key="var_inv_uploader",
            )

            inv_map = {}
            if up_invs:
                inv_dfs = [parse_supplier_invoice_file(f) for f in up_invs]
                inv_dfs = [d for d in inv_dfs if not d.empty]
                if inv_dfs:
                    inv_all = pd.concat(inv_dfs, ignore_index=True)
                    inv_all["_k"] = inv_all["sub_material"].apply(strict_alnum_key)
                    for _, ir in inv_all.iterrows():
                        inv_map[ir["_k"]] = ir.to_dict()
                    st.success(f"📄 Parsed **{len(inv_all)} invoice line(s)** from {len(up_invs)} file(s). Auto-matched rates pre-filled below!")

            # Build editable actuals grid pre-filled with matched invoice rates (or quoted estimates)
            init_actuals = []
            for _, r in q_calc.iterrows():
                k = strict_alnum_key(r["sub_material"])
                inv_hit = inv_map.get(k)
                init_actuals.append({
                    "sub_material": r["sub_material"],
                    "actual_qty": float(inv_hit["actual_qty"]) if inv_hit else float(r.get("purchase_qty", r["qty"])),
                    "actual_net_unit_rate": float(inv_hit["actual_net_unit_rate"]) if inv_hit else round(float(r["Net Purchase Unit"]), 2),
                    "vendor_name": str(inv_hit["vendor_name"]) if inv_hit else "",
                    "invoice_no": str(inv_hit["invoice_no"]) if inv_hit else "",
                })

            edited_actuals = st.data_editor(
                pd.DataFrame(init_actuals),
                width="stretch",
                hide_index=True,
                disabled=["sub_material"],
                column_config={
                    "sub_material": st.column_config.TextColumn("Sub Material", width="large"),
                    "actual_qty": st.column_config.NumberColumn("Actual Bought QTY", min_value=0.0, format="%.2f"),
                    "actual_net_unit_rate": st.column_config.NumberColumn("Actual Paid Net Unit ₹", min_value=0.0, format="%.2f"),
                    "vendor_name": st.column_config.TextColumn("Supplier / Vendor"),
                    "invoice_no": st.column_config.TextColumn("Bill / Invoice No"),
                },
                key=f"var_editor_{q_snap.get('id', v_idx)}",
            )

            var_df, v_sum = compute_purchase_variance(q_calc, edited_actuals, basic_quoted_total=q_sum["basic_total"])

            vk1, vk2, vk3, vk4 = st.columns(4)
            vk1.metric("Estimated Purchase Cost", f"₹ {v_sum['tot_est_purchase']:,.2f}")
            vk2.metric("Actual Paid to Vendors", f"₹ {v_sum['tot_actual_paid']:,.2f}", delta=f"₹ {v_sum['tot_cost_variance']:+,.2f}", delta_color="inverse")
            vk3.metric("Quoted Est. Profit", f"₹ {v_sum['est_profit']:,.2f}")
            vk4.metric("True Realized Profit", f"₹ {v_sum['realized_profit']:,.2f}", delta=f"{v_sum['realized_margin_pct']:.1f}% realized")

            st.dataframe(var_df, width="stretch", hide_index=True)

            va1, va2 = st.columns([1.2, 1.8])
            with va1:
                st.download_button(
                    "⬇️ Download Variance Audit Report (.xlsx)",
                    data=build_variance_excel(var_df, v_sum, f"Annexure {q_snap['annexure_no']} Rev {q_snap['revision']}"),
                    file_name=f"Variance_Audit_{q_snap['annexure_no']}_Rev{q_snap['revision']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                )
            with va2:
                upd_mode = st.radio(
                    "Rate Update Mode:",
                    ["Back-Calculate Gross List Rate (keep existing Discount %)", "Save Actual Net Rate directly (set Discount = 0%)"],
                    horizontal=True,
                    key="var_master_upd_mode",
                )
                if st.button("🔄 Update Mastersheet with Latest Actual Vendor Rates", type="primary", width="stretch"):
                    upd_m = master_df.copy()
                    upd_m["_k"] = upd_m["sub_material"].apply(strict_alnum_key)
                    updated_cnt = 0
                    for _, ar in edited_actuals.iterrows():
                        act_u = float(ar["actual_net_unit_rate"])
                        if act_u <= 0:
                            continue
                        ak = strict_alnum_key(ar["sub_material"])
                        mask = upd_m["_k"] == ak
                        if mask.any():
                            idx0 = upd_m[mask].index[0]
                            if upd_mode.startswith("Back-Calculate"):
                                cur_d = float(upd_m.at[idx0, "discount"])
                                new_list = act_u / (1.0 - cur_d / 100.0) if cur_d < 100.0 else act_u
                                upd_m.at[idx0, "purchase_price"] = round(new_list, 2)
                            else:
                                upd_m.at[idx0, "purchase_price"] = round(act_u, 2)
                                upd_m.at[idx0, "discount"] = 0.0
                            updated_cnt += 1
                    save_mastersheet(
                        upd_m.drop(columns=["_k"]),
                        audit_reason=f"Invoice Variance Sync (Job {q_snap['annexure_no']} Rev {q_snap['revision']})",
                    )
                    st.success(f"✅ Updated {updated_cnt} Mastersheet item(s) with latest actual vendor rates & recorded in Audit Log!")
                    st.rerun()

    # --------------------------------------------------------
    # SUB-TAB 2: 1-CLICK DISPATCH PACK (PACKING LIST + QR LABELS)
    # --------------------------------------------------------
    with sub_disp:
        st.subheader("🚚 1-Click Dispatch Pack (Site Packing List + QR Carton Labels)")
        if not history_list:
            st.info("Save a quotation in **History** first to generate its Site Packing List & QR Carton Labels.")
        else:
            dp_labels = [
                f"Annexure {h['annexure_no']} (Rev {h['revision']}) — {h.get('customer', 'N/A')} ({h.get('item_count', len(h.get('items', [])))} items)"
                for h in history_list
            ]
            dp_idx = st.selectbox("Select Order / Quotation to Dispatch:", options=range(len(dp_labels)), format_func=lambda i: dp_labels[i], key="disp_quote_sel")
            d_snap = history_list[dp_idx]

            dc1, dc2, dc3, dc4 = st.columns(4)
            with dc1:
                challan_no = st.text_input("Delivery Challan / DC No", value=f"DC-{d_snap['annexure_no']}-01", key="dp_dc_no")
            with dc2:
                disp_date = st.text_input("Dispatch Date", value=datetime.now().strftime("%d-%m-%Y"), key="dp_date")
            with dc3:
                vehicle_no = st.text_input("Vehicle / LR No", placeholder="e.g. MH-12-XX-1234", key="dp_veh")
            with dc4:
                transporter = st.text_input("Transporter / Courier", value="By Road / Tempo", key="dp_trans")

            # Auto-assign Box Numbers by Main Material group + pull Bin Location from Store Stock
            st_bin_map = {}
            if not store_stock_df.empty:
                for _, sr in store_stock_df.iterrows():
                    st_bin_map[strict_alnum_key(sr["sub_material"])] = str(sr.get("bin_location", "")).strip()

            d_items = pd.DataFrame(d_snap.get("items", []))
            cat_to_box = {cat: f"BOX-{i:02d}" for i, cat in enumerate(dict.fromkeys(d_items["main_material"].tolist()), start=1)}
            pack_init = pd.DataFrame([
                {
                    "Box No": cat_to_box.get(r["main_material"], "BOX-01"),
                    "Main Material": r["main_material"],
                    "Sub Material": r["sub_material"],
                    "Dispatch QTY": float(r.get("qty", 0.0)),
                    "Pack / Remark": st_bin_map.get(strict_alnum_key(r["sub_material"]), ""),
                }
                for _, r in d_items.iterrows()
            ])

            st.caption("Edit **Box No** to combine or split cartons (e.g., move items into `BOX-01`, `BOX-02`), and add Gross Weight or Pack Notes.")
            edited_pack = st.data_editor(
                pack_init,
                width="stretch",
                hide_index=True,
                key=f"pack_editor_{d_snap.get('id', dp_idx)}",
                column_config={
                    "Box No": st.column_config.TextColumn("Box / Carton No", required=True),
                    "Main Material": st.column_config.TextColumn("Main Material", disabled=True),
                    "Sub Material": st.column_config.TextColumn("Sub Material", width="large", disabled=True),
                    "Dispatch QTY": st.column_config.NumberColumn("Dispatch QTY", min_value=0.0, format="%.2f"),
                    "Pack / Remark": st.column_config.TextColumn("Bin / Gross Wt / Pack Note"),
                },
            )

            dmeta = {
                "company_name": d_snap.get("company_name", "Aryavarta Automation"),
                "annexure_no": d_snap.get("annexure_no", ""),
                "revision": d_snap.get("revision", 0),
                "customer": d_snap.get("customer", ""),
                "project": d_snap.get("project", ""),
                "challan_no": challan_no.strip() or f"DC-{d_snap['annexure_no']}",
                "dispatch_date": disp_date.strip(),
                "vehicle_no": vehicle_no.strip() or "-",
                "transporter": transporter.strip() or "-",
            }

            st.metric("Total Cartons Ready for Dispatch", int(edited_pack["Box No"].nunique()))

            dl_p1, dl_p2, dl_p3 = st.columns(3)
            with dl_p1:
                st.download_button(
                    "⬇️ Packing List & Challan (Excel)",
                    data=build_packing_list_excel(edited_pack, dmeta),
                    file_name=f"PackingList_{dmeta['challan_no']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    width="stretch",
                )
            with dl_p2:
                if HAS_FPDF:
                    st.download_button(
                        "⬇️ Packing List & Challan (PDF)",
                        data=build_packing_list_pdf(edited_pack, dmeta, logo_bytes=logo_bytes),
                        file_name=f"PackingList_{dmeta['challan_no']}.pdf",
                        mime="application/pdf",
                        width="stretch",
                    )
            with dl_p3:
                if HAS_FPDF:
                    if not HAS_QRCODE:
                        st.caption("⚠️ Add `qrcode[pil]>=7.4.2` to `requirements.txt` for QR images.")
                    st.download_button(
                        "⬇️ Printable QR Carton Labels (A4 PDF)",
                        data=build_qr_carton_labels_pdf(edited_pack, dmeta),
                        file_name=f"QR_Carton_Labels_{dmeta['challan_no']}.pdf",
                        mime="application/pdf",
                        width="stretch",
                    )

    # --------------------------------------------------------
    # SUB-TAB 3: IMMUTABLE CHANGE & PRICE AUDIT LOG (READ-ONLY)
    # --------------------------------------------------------
    with sub_audit:
        st.subheader("🕵️ Immutable Change & Price Audit Log (Read-Only)")
        if not is_manager:
            st.warning("🔒 Unlock **Manager Mode** in the left sidebar to view the immutable price & action audit trail.")
        else:
            audit_df_view = load_audit_log()
            if audit_df_view.empty:
                st.info("No audit events recorded yet. Any Mastersheet price edit, addition, deletion, Manager approval, or stock deduction will appear here automatically.")
            else:
                af1, af2 = st.columns([1.2, 2.0])
                with af1:
                    mod_filter = st.multiselect(
                        "Filter Module:",
                        options=sorted(audit_df_view["module"].unique().tolist()),
                        default=sorted(audit_df_view["module"].unique().tolist()),
                        key="audit_mod_filter",
                    )
                with af2:
                    a_search = st.text_input("🔎 Search Audit Log (item, user, action, ref):", key="audit_search_in")

                filt = audit_df_view[audit_df_view["module"].isin(mod_filter)]
                if a_search.strip():
                    q_low = a_search.strip().lower()
                    filt = filt[filt.apply(lambda r: q_low in " ".join(r.values).lower(), axis=1)]

                st.caption(f"Showing **{len(filt)}** immutable event(s) (newest first). Entries cannot be edited or deleted from the UI.")
                st.dataframe(filt, width="stretch", hide_index=True)

                st.download_button(
                    "⬇️ Export Audit Log CSV",
                    data=filt.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"SundryQuote_Audit_Log_{date.today().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                )
