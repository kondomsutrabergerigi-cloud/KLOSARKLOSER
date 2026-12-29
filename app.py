import io
import time
from datetime import date
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Portal SO & Daily Performance", page_icon="📊", layout="wide")

APP_PASSWORD = "AREA21KDR"

API_ENDPOINTS = {
    "so": "https://app.alfastore.co.id/prd/api/rpt/laporan_so/prosentase_so",
    "daily": "https://app.alfastore.co.id/prd/api/rpt/laporan/daily_performance",
}

# Biarkan kosong agar tidak perlu NIK.
# Jika server API ternyata mewajibkan userId, isi di sini (misal: "20010907").
DEFAULT_USER_ID = ""

ALLOWED_STORES = {
    "2M22": "KSO BEDALI KEDIRI", "2M54": "RAYA KANDAT KEDIRI", "2M63": "WATES BARU KEDIRI",
    "M173": "KILISUCI KEDIRI", "M1K6": "KSB TAWANG WATES KDR", "M1O7": "KSO KANDAT KEDIRI",
    "M204": "TAWANG WATES KEDIRI", "M2C5": "KSO SELODONO KEDIRI", "M2C8": "KSO RINGINREJO KDR",
    "M2H2": "KSO RINGINSARI KDR", "M578": "SPBU KAP TENDEAN KDR", "2M18": "KSO PLOSO MOJO KDR",
    "2M52": "KSO BENDOSARI KEDIRI", "2M56": "KSO KOLAK KEDIRI", "2M68": "KSO KRAJAN KEDIRI",
    "M1F9": "KSO KRAS KEDIRI", "M1V4": "KSO BRANGGAHAN KDR", "M1W6": "KSO TALES KEDIRI",
    "M2G5": "KSO DUKUH KEDIRI", "M2G6": "KSO PELAS KEDIRI", "2MG6": "KSO KRANDANG KEDIRI",
}


def pick_field(obj: dict, keys: list, fallback=0):
    up = {str(k).upper().strip(): v for k, v in (obj or {}).items()}
    for k in keys:
        val = up.get(k.upper())
        if val is not None and val != "":
            return val
    return fallback


def to_number(val):
    if isinstance(val, (int, float)):
        return val
    if not isinstance(val, str):
        return 0 if val is None else val
    cleaned = "".join(ch for ch in val if ch.isdigit() or ch in ",.-").strip()
    if not cleaned:
        return 0
    if "," in cleaned and cleaned.rfind(",") > cleaned.rfind("."):
        normalized = cleaned.replace(".", "").replace(",", ".")
    else:
        normalized = cleaned.replace(",", "")
    try:
        return float(normalized)
    except ValueError:
        return val


def normalize_rows(data):
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        for key in ("data", "result", "rows", "records", "items"):
            candidate = data.get(key)
            if isinstance(candidate, list):
                return candidate
            if isinstance(candidate, dict):
                return [candidate]
        upper_keys = {str(k).upper() for k in data.keys()}
        if upper_keys & {"NET_SALES", "SPD", "STD", "APC", "PLU", "RAK", "GM_RUPIAH", "GM%"}:
            return [data]
    return []


def call_api(action: str, store_id: str, tgl_str: str, token: str = ""):
    url = API_ENDPOINTS[action]
    params = {
        "storeId": store_id,
        "dateTx": tgl_str,
        "tanggal": tgl_str,
    }
    if DEFAULT_USER_ID:
        params["userId"] = DEFAULT_USER_ID

    headers = {"Accept": "application/json"}
    if token.strip():
        headers["Authorization"] = f"Bearer {token.strip()}"

    resp = requests.get(url, params=params, headers=headers, timeout=30)
    if resp.status_code != 200:
        raise RuntimeError(f"HTTP {resp.status_code}: {resp.text[:300]}")

    payload = resp.json()
    if isinstance(payload, dict) and str(payload.get("status", "")).lower() == "error":
        raise RuntimeError(payload.get("message", "API mengembalikan status error"))

    return normalize_rows(payload)


def df_to_excel_bytes(df: pd.DataFrame, sheet_name: str) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return buf.getvalue()


# ---------------- LOGIN ----------------
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False

if not st.session_state.logged_in:
    st.title("🔒 Login Portal Area")
    pwd = st.text_input("Password Akses", type="password")
    if st.button("Masuk"):
        if pwd == APP_PASSWORD:
            st.session_state.logged_in = True
            st.rerun()
        else:
            st.error("Password salah!")
    st.stop()

# ---------------- DASHBOARD ----------------
col_title, col_logout = st.columns([5, 1])
with col_title:
    st.title("📊 Portal Laporan SO & Daily Performance (Excel)")
with col_logout:
    if st.button("🚪 Keluar"):
        st.session_state.logged_in = False
        st.rerun()

c1, c2 = st.columns(2)
with c1:
    tgl_pilih = st.date_input("Tanggal Laporan", value=date.today())
with c2:
    token_input = st.text_input("Bearer Token (Opsional)", type="password")

tgl_str = tgl_pilih.strftime("%d-%m-%Y")
auto_save_local = st.checkbox("Auto-simpan file Excel (.xlsx) langsung ke folder aplikasi", value=True)

tab1, tab2 = st.tabs(["📦 Persentase SO (Per Rak)", "📈 Daily Performance (All 21 Toko)"])

# ---------------- TAB 1: PERSENTASE SO ----------------
with tab1:
    st.subheader("Persentase SO — Urut Per Rak (PLU, DESP, RAK, RUPIAH)")
    store_options = [f"{k} - {v}" for k, v in ALLOWED_STORES.items()]
    selected_label = st.selectbox("Pilih Toko (21 Toko Terdaftar)", store_options)
    selected_kode = selected_label.split(" - ")[0]

    if st.button("🔄 Tarik Data Persentase SO"):
        with st.spinner(f"Menarik data SO toko {selected_kode}..."):
            try:
                raw = call_api("so", selected_kode, tgl_str, token_input)
                if not raw:
                    st.warning(f"Data SO kosong untuk toko {selected_kode} pada tanggal {tgl_str}.")
                else:
                    rows = [
                        {
                            "PLU": pick_field(item, ["PLU", "KODE_PLU", "PRDCD"], ""),
                            "DESP": pick_field(item, ["DESP", "DESKRIPSI", "NAMA_BARANG", "DESC", "DESCRIPTION"], ""),
                            "RAK": pick_field(item, ["RAK", "KODE_RAK", "NO_RAK", "SHELF"], ""),
                            "RUPIAH": to_number(pick_field(item, ["RUPIAH", "RP_SELISIH", "SELISIH_RP", "AMOUNT"], 0)),
                        }
                        for item in raw
                    ]
                    df_so = pd.DataFrame(rows).sort_values(by=["RAK", "PLU"]).reset_index(drop=True)
                    st.session_state["df_so"] = df_so
                    st.session_state["so_kode"] = selected_kode
                    st.session_state["so_tgl"] = tgl_str

                    fname = f"Persentase_SO_{selected_kode}_{tgl_str}.xlsx"
                    if auto_save_local:
                        df_so.to_excel(fname, index=False, sheet_name=f"SO_{selected_kode}")
                        st.success(f"Berhasil memuat {len(df_so)} item & tersimpan otomatis sebagai `{fname}`")
                    else:
                        st.success(f"Berhasil memuat {len(df_so)} item untuk toko {selected_kode}.")
            except Exception as e:
                st.error(f"Gagal menarik data SO: {e}")

    if "df_so" in st.session_state:
        df_so = st.session_state["df_so"]
        kode_saved = st.session_state.get("so_kode", selected_kode)
        tgl_saved = st.session_state.get("so_tgl", tgl_str)
        st.dataframe(df_so, use_container_width=True)
        st.download_button(
            label="📥 Download Excel SO (.xlsx)",
            data=df_to_excel_bytes(df_so, f"SO_{kode_saved}"),
            file_name=f"Persentase_SO_{kode_saved}_{tgl_saved}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ---------------- TAB 2: DAILY PERFORMANCE ----------------
with tab2:
    st.subheader("Auto-Tarik Daily Performance (21 Toko) & Rekam ke Excel")
    if st.button("🚀 Tarik Semua 21 Toko & Rekam Excel"):
        progress = st.progress(0)
        status_text = st.empty()
        all_rows = []
        failed = []
        last_err = ""
        entries = list(ALLOWED_STORES.items())

        for i, (kode, nama) in enumerate(entries):
            status_text.info(f"Menarik ({i + 1}/{len(entries)}): {kode} - {nama}...")
            progress.progress((i + 1) / len(entries))
            try:
                recs = call_api("daily", kode, tgl_str, token_input)
                for r in recs:
                    all_rows.append({
                        "KODE_TOKO": kode,
                        "NAMA_TOKO": nama,
                        "TANGGAL": tgl_str,
                        "NET_SALES": to_number(pick_field(r, ["NET_SALES", "NETSALES", "SALES", "OMZET"], 0)),
                        "SPD": to_number(pick_field(r, ["SPD"], 0)),
                        "STD": to_number(pick_field(r, ["STD"], 0)),
                        "APC": to_number(pick_field(r, ["APC"], 0)),
                        "GM%": to_number(pick_field(r, ["GM%", "GM_PERSEN", "GM_PCT", "GMPERSEN", "GM_PERCENT"], 0)),
                        "GM_RUPIAH": to_number(pick_field(r, ["GM_RUPIAH", "GM_RP", "GMRUPIAH", "GM"], 0)),
                    })
            except Exception as e:
                failed.append(kode)
                last_err = str(e)
            time.sleep(0.15)

        if all_rows:
            df_daily = pd.DataFrame(all_rows)
            st.session_state["df_daily"] = df_daily
            st.session_state["daily_tgl"] = tgl_str

            fname = f"Daily_Performance_21Toko_{tgl_str}.xlsx"
            if auto_save_local:
                df_daily.to_excel(fname, index=False, sheet_name="Daily_Perf_21_Toko")
            info_gagal = f" | Gagal ({len(failed)}): {', '.join(failed)}" if failed else ""
            status_text.success(
                f"Selesai! Terkumpul {len(df_daily)} baris{info_gagal}."
                + (f" Tersimpan otomatis sebagai `{fname}`" if auto_save_local else "")
            )
        else:
            status_text.error(f"Tidak ada data Daily Performance yang berhasil ditarik. Detail: {last_err}")

    if "df_daily" in st.session_state:
        df_daily = st.session_state["df_daily"]
        tgl_saved = st.session_state.get("daily_tgl", tgl_str)
        st.dataframe(df_daily, use_container_width=True)
        st.download_button(
            label="📥 Download Excel All 21 Toko (.xlsx)",
            data=df_to_excel_bytes(df_daily, "Daily_Perf_21_Toko"),
            file_name=f"Daily_Performance_21Toko_{tgl_saved}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )