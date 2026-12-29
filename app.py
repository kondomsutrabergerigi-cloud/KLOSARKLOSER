import base64
import io
import re
import time
from datetime import date
from html.parser import HTMLParser
import pandas as pd
import requests
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Portal SO & Daily Performance", page_icon="📊", layout="wide")

SUPABASE_URL = "https://zgzrjgnjndkuciqcfgst.supabase.co"
SUPABASE_ANON_KEY = "sb_publishable_5MUokdbOPtGJSMxevg_kZQ_FOWTcWpR"
EMAIL_DOMAIN = "klerek.local"

ALLOWED_STORES = {
    "2M22": "KSO BEDALI KEDIRI", "2M54": "RAYA KANDAT KEDIRI", "2M63": "WATES BARU KEDIRI",
    "M173": "KILISUCI KEDIRI", "M1K6": "KSB TAWANG WATES KDR", "M1O7": "KSO KANDAT KEDIRI",
    "M204": "TAWANG WATES KEDIRI", "M2C5": "KSO SELODONO KEDIRI", "M2C8": "KSO RINGINREJO KDR",
    "M2H2": "KSO RINGINSARI KDR", "M578": "SPBU KAP TENDEAN KDR", "2M18": "KSO PLOSO MOJO KDR",
    "2M52": "KSO BENDOSARI KEDIRI", "2M56": "KSO KOLAK KEDIRI", "2M68": "KSO KRAJAN KEDIRI",
    "M1F9": "KSO KRAS KEDIRI", "M1V4": "KSO BRANGGAHAN KDR", "M1W6": "KSO TALES KEDIRI",
    "M2G5": "KSO DUKUH KEDIRI", "M2G6": "KSO PELAS KEDIRI", "2MG6": "KSO KRANDANG KEDIRI",
}


class SimpleTableParser(HTMLParser):
    """Stack-based HTML table parser (mendukung nested <table>)."""
    def __init__(self):
        super().__init__()
        self.tables = []
        self._stack = []

    def handle_starttag(self, tag, attrs):
        attrs_d = dict(attrs)
        if tag == "table":
            tbl = {
                "class": (attrs_d.get("class") or "").lower(),
                "thead": [],
                "tbody": [],
                "section": "tbody",
                "cur_row": None,
                "cur_cell": None,
                "cur_colspan": 1,
            }
            self._stack.append(tbl)
            self.tables.append(tbl)
        elif self._stack:
            tbl = self._stack[-1]
            if tag == "thead":
                tbl["section"] = "thead"
            elif tag == "tbody":
                tbl["section"] = "tbody"
            elif tag == "tr":
                tbl["cur_row"] = []
            elif tag in ("td", "th") and tbl["cur_row"] is not None:
                tbl["cur_cell"] = []
                try:
                    tbl["cur_colspan"] = max(1, int(attrs_d.get("colspan", 1)))
                except ValueError:
                    tbl["cur_colspan"] = 1

    def handle_data(self, data):
        if self._stack:
            tbl = self._stack[-1]
            if tbl["cur_cell"] is not None:
                tbl["cur_cell"].append(data)

    def handle_endtag(self, tag):
        if not self._stack:
            return
        tbl = self._stack[-1]
        if tag in ("td", "th") and tbl["cur_cell"] is not None:
            txt = re.sub(r"\s+", " ", "".join(tbl["cur_cell"]).replace("\xa0", " ")).strip()
            if tbl["cur_row"] is not None:
                tbl["cur_row"].append((txt, tbl["cur_colspan"]))
            tbl["cur_cell"] = None
        elif tag == "tr" and tbl["cur_row"] is not None:
            if tbl["cur_row"]:
                tbl[tbl["section"]].append(tbl["cur_row"])
            tbl["cur_row"] = None
        elif tag == "table":
            self._stack.pop()


def parse_num(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    neg = s.startswith("-") or (s.startswith("(") and s.endswith(")"))
    s = re.sub(r"[()Rp\s%]", "", s, flags=re.IGNORECASE).lstrip("-")
    if re.match(r"^\d{1,3}(\.\d{3})+(,\d+)?$", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.match(r"^\d{1,3}(,\d{3})+(\.\d+)?$", s):
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        n = float(s)
        return -abs(n) if neg else n
    except ValueError:
        return None


def parse_daily_performance_html(html_str: str) -> dict:
    parser = SimpleTableParser()
    parser.feed(html_str)
    avg_cells, tot_cells = None, None
    for tbl in parser.tables:
        for row in tbl["thead"] + tbl["tbody"]:
            cells = [c[0] for c in row]
            if not cells:
                continue
            first = cells[0].upper()
            if first == "AVG":
                avg_cells = cells
            elif first == "TOTAL":
                tot_cells = cells

    res = {
        "NET_SALES": 0,
        "SPD": 0,
        "STD": 0.0,
        "APC": 0,
        "GM_PCT_RAW": 0.0,  # disimpan sebagai desimal (0.1851 untuk 18.51%)
        "GM_RUPIAH": 0,
    }
    if tot_cells and len(tot_cells) > 1:
        net = parse_num(tot_cells[1])
        if net is not None:
            res["NET_SALES"] = round(net)
    if avg_cells:
        if len(avg_cells) > 1:
            spd = parse_num(avg_cells[1])
            if spd is not None:
                res["SPD"] = round(spd)
        if len(avg_cells) > 5:
            std = parse_num(avg_cells[5])
            if std is not None:
                res["STD"] = round(std, 2)
        if len(avg_cells) > 7:
            apc = parse_num(avg_cells[7])
            if apc is not None:
                res["APC"] = round(apc)
        if len(avg_cells) > 9:
            gm_pct = parse_num(avg_cells[9])
            if gm_pct is not None:
                res["GM_PCT_RAW"] = round(gm_pct / 100.0, 6)

    if res["NET_SALES"] and res["GM_PCT_RAW"]:
        res["GM_RUPIAH"] = round(res["NET_SALES"] * res["GM_PCT_RAW"])
    return res


def parse_so_html(html_str: str) -> list:
    parser = SimpleTableParser()
    parser.feed(html_str)
    if not parser.tables:
        return []

    dt_tables = [t for t in parser.tables if "datatable" in t["class"]]
    candidates = dt_tables if dt_tables else parser.tables
    best = max(candidates, key=lambda t: len(t["thead"]) + len(t["tbody"]))

    thead_trs = best["thead"]
    tbody_trs = best["tbody"]
    all_trs = tbody_trs if tbody_trs else thead_trs

    headers = []
    if len(thead_trs) == 1:
        headers = [txt for txt, _ in thead_trs[0]]
    elif len(thead_trs) >= 2:
        r0 = thead_trs[0]
        r1 = [txt for txt, _ in thead_trs[1]]
        r1_idx = 0
        for txt, cs in r0:
            if cs > 1:
                for _ in range(cs):
                    sub = r1[r1_idx] if r1_idx < len(r1) else ""
                    r1_idx += 1
                    headers.append(f"{txt} {sub}".strip())
            else:
                headers.append(txt)
    elif all_trs:
        headers = [txt or f"Kolom_{i+1}" for i, (txt, _) in enumerate(all_trs[0])]

    norm_h = [h.lower() for h in headers]

    def find_idx(patterns):
        for i, h in enumerate(norm_h):
            if any(p in h for p in patterns):
                return i
        return -1

    i_plu = find_idx(["plu", "prdcd", "kode"])
    i_name = find_idx(["deskripsi", "descp", "desc", "nama barang", "nama", "barang"])
    i_rak = find_idx(["rack", "rak", "shelv", "lokasi"])
    i_fisik = find_idx(["stock fisik", "stok fisik", "qty fisik", "fisik", "actual", "aktual", "qty so"])
    i_rp = find_idx(["selisih rupiah", "avg cost", "selisih rp", "rupiah", "nsb", "rp"])

    start = 0 if (thead_trs and tbody_trs) else 1
    out = []
    for row in all_trs[start:]:
        cells = [txt for txt, _ in row]
        if len(cells) < 3:
            continue
        joined = " ".join(cells).lower()
        if joined.startswith("total") or "grand total" in joined:
            continue
        rp_num = parse_num(cells[i_rp]) if (i_rp != -1 and i_rp < len(cells)) else None
        fisik_num = parse_num(cells[i_fisik]) if (i_fisik != -1 and i_fisik < len(cells)) else None
        out.append({
            "PLU": cells[i_plu] if (i_plu != -1 and i_plu < len(cells)) else "-",
            "DESP": cells[i_name] if (i_name != -1 and i_name < len(cells)) else "-",
            "RAK": cells[i_rak] if (i_rak != -1 and i_rak != i_name and i_rak < len(cells)) else "-",
            "STOK_FISIK": fisik_num if fisik_num is not None else "-",
            "RUPIAH": round(rp_num) if rp_num is not None else 0,
        })
    return out


def supabase_login(username: str, password: str) -> dict:
    u = username.strip()
    email = u.lower() if "@" in u else f"{u.lower()}@{EMAIL_DOMAIN}"
    r = requests.post(
        f"{SUPABASE_URL}/auth/v1/token?grant_type=password",
        headers={"apikey": SUPABASE_ANON_KEY, "Content-Type": "application/json"},
        json={"email": email, "password": password},
        timeout=20,
    )
    d = r.json() if r.content else {}
    if not r.ok or not d.get("access_token"):
        raise RuntimeError(d.get("error_description") or "Username / password salah.")
    return d


def portal_api(action: str, token: str, body: dict) -> dict:
    r = requests.post(
        f"{SUPABASE_URL}/functions/v1/portal-api?action={action}",
        headers={
            "Authorization": f"Bearer {token}",
            "apikey": SUPABASE_ANON_KEY,
            "Content-Type": "application/json",
        },
        json=body,
        timeout=35,
    )
    d = r.json() if r.content else {}
    if not r.ok:
        raise RuntimeError(d.get("error") or f"HTTP {r.status_code}")
    return d


def df_to_excel_bytes(df: pd.DataFrame, sheet_name: str, formats: dict = None) -> bytes:
    """Export DataFrame ke Excel dengan format ribuan, desimal, persen, header rapi & auto-width."""
    buf = io.BytesIO()
    sname = sheet_name[:31]
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sname)
        ws = writer.sheets[sname]

        hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        hdr_font = Font(color="FFFFFF", bold=True)
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        if formats:
            for col_idx, col_name in enumerate(df.columns, start=1):
                fmt = formats.get(col_name)
                if fmt:
                    for row_idx in range(2, len(df) + 2):
                        ws.cell(row=row_idx, column=col_idx).number_format = fmt

        for col_idx, col_name in enumerate(df.columns, start=1):
            max_len = len(str(col_name))
            for val in df[col_name].astype(str):
                if len(val) > max_len:
                    max_len = len(val)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 45)

    return buf.getvalue()


# ---------------- LOGIN (SUPABASE PORTAL) ----------------
if "access_token" not in st.session_state:
    st.title("🔒 Login Portal SO & Daily Performance")
    st.caption("Login menggunakan akun Portal ANOMALI AREA (tanpa input NIK saat tarik data).")
    uname = st.text_input("Username / Kode Toko")
    upass = st.text_input("Password", type="password")
    if st.button("Masuk"):
        if not uname or not upass:
            st.warning("Isi Username dan Password.")
        else:
            try:
                sess = supabase_login(uname, upass)
                me = portal_api("me", sess["access_token"], {})
                st.session_state["access_token"] = sess["access_token"]
                st.session_state["me"] = me
                st.rerun()
            except Exception as e:
                st.error(str(e))
    st.stop()

# ---------------- DASHBOARD ----------------
me = st.session_state.get("me", {})
token = st.session_state["access_token"]

c_title, c_out = st.columns([5, 1])
with c_title:
    st.title("📊 Portal SO & Daily Performance (Auto-Excel)")
    st.caption(f"👤 {me.get('username', '-')} • Role: {me.get('role', '-')}")
with c_out:
    if st.button("🚪 Keluar"):
        st.session_state.clear()
        st.rerun()

tab1, tab2 = st.tabs(["📦 Persentase SO (Per Rak)", "📈 Daily Performance (All 21 Toko)"])

# ---------------- TAB 1: PERSENTASE SO ----------------
with tab1:
    st.subheader("Persentase SO — Urut Per Rak (Selisih Rp ≠ 0)")
    c1, c2 = st.columns(2)
    with c1:
        so_tgl = st.date_input("Tanggal SO", value=date.today(), key="so_tgl_input")
    with c2:
        store_opts = [f"{k} - {v}" for k, v in ALLOWED_STORES.items()]
        selected_label = st.selectbox("Pilih Toko (21 Toko)", store_opts)
        selected_kode = selected_label.split(" - ")[0]

    if st.button("🔄 Tarik Data Persentase SO"):
        dmy = so_tgl.strftime("%d-%m-%Y")
        ymd = so_tgl.strftime("%Y-%m-%d")
        with st.spinner(f"Menarik Prosentase SO toko {selected_kode} ({dmy})..."):
            try:
                res = portal_api(
                    "proxy",
                    token,
                    {
                        "endpoint_key": "5_4_Selisih_Modifikasi",
                        "store_id": selected_kode,
                        "date": ymd,
                        "method": "GET",
                        "send_as": "query",
                        "params": {"dateSo": dmy},
                    },
                )
                if not res.get("ok"):
                    st.error(res.get("error") or "Gagal menarik data SO.")
                elif res.get("status") == 204:
                    st.warning("Data SO kosong untuk tanggal dan toko ini.")
                elif res.get("base64"):
                    html_str = base64.b64decode(res["base64"]).decode("utf-8", errors="ignore")
                    rows = parse_so_html(html_str)
                    if not rows:
                        st.warning("Tidak ada item selisih SO pada tanggal ini.")
                        with st.expander("🔍 Lihat cuplikan HTML mentah dari server"):
                            st.code(html_str[:2500], language="html")
                    else:
                        df_so = pd.DataFrame(rows)
                        total_awal = len(df_so)
                        # Otomatis buang yang selisih RUPIAH = 0
                        df_so = df_so[df_so["RUPIAH"].fillna(0) != 0]
                        if df_so.empty:
                            st.info(f"✅ Dari {total_awal} item, tidak ada yang memiliki selisih rupiah (semua Rp 0).")
                            st.session_state.pop("df_so", None)
                        else:
                            # Tetap sortir per RAK, lalu PLU
                            df_so = df_so.sort_values(by=["RAK", "PLU"]).reset_index(drop=True)
                            st.session_state["df_so"] = df_so
                            st.session_state["so_meta"] = (selected_kode, dmy)
                            st.success(
                                f"Berhasil menarik {len(df_so)} item berselisih "
                                f"(dari {total_awal} total item, Rp 0 otomatis dibuang) — urut per RAK."
                            )
                else:
                    st.warning("Format response bukan HTML yang diharapkan.")
            except Exception as e:
                st.error(f"Gagal menarik SO: {e}")

    if "df_so" in st.session_state:
        df_so = st.session_state["df_so"]
        kode_s, dmy_s = st.session_state["so_meta"]
        st.dataframe(
            df_so,
            use_container_width=True,
            column_config={
                "RUPIAH": st.column_config.NumberColumn("RUPIAH", format="Rp %d"),
            },
        )
        so_formats = {"STOK_FISIK": "#,##0", "RUPIAH": "#,##0"}
        st.download_button(
            "📥 Download Excel SO (.xlsx)",
            data=df_to_excel_bytes(df_so, f"SO_{kode_s}", so_formats),
            file_name=f"Persentase_SO_{kode_s}_{dmy_s}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ---------------- TAB 2: DAILY PERFORMANCE 21 TOKO ----------------
with tab2:
    st.subheader("Auto-Tarik Daily Performance 21 Toko (NET_SALES, SPD, STD, APC, GM%, GM_RUPIAH)")
    c1, c2 = st.columns(2)
    with c1:
        dp_from = st.date_input("Dari Tanggal", value=date.today(), key="dp_from")
    with c2:
        dp_to = st.date_input("Sampai Tanggal", value=date.today(), key="dp_to")

    if st.button("🚀 Tarik Semua 21 Toko"):
        p1 = dp_from.strftime("%d-%m-%Y")
        p2 = dp_to.strftime("%d-%m-%Y")
        date_key = f"{dp_from.strftime('%Y-%m-%d')}_sd_{dp_to.strftime('%Y-%m-%d')}"
        entries = list(ALLOWED_STORES.items())
        prog = st.progress(0)
        status_box = st.empty()
        rows_all = []
        failed = []
        last_err = ""

        for i, (kode, nama) in enumerate(entries):
            status_box.info(f"Menarik ({i+1}/{len(entries)}): {kode} - {nama}...")
            prog.progress((i + 1) / len(entries))
            try:
                res = portal_api(
                    "proxy",
                    token,
                    {
                        "endpoint_key": "6_1_Report_Daily_Performance",
                        "store_id": kode,
                        "date": date_key,
                        "method": "GET",
                        "send_as": "query",
                        "params": {"periode1": p1, "periode2": p2},
                        "silent_log": True,
                    },
                )
                if res.get("ok") and res.get("base64"):
                    html_str = base64.b64decode(res["base64"]).decode("utf-8", errors="ignore")
                    parsed = parse_daily_performance_html(html_str)
                    rows_all.append({
                        "KODE_TOKO": kode,
                        "NAMA_TOKO": nama,
                        "PERIODE": f"{p1} s/d {p2}" if p1 != p2 else p1,
                        "NET_SALES": parsed["NET_SALES"],
                        "SPD": parsed["SPD"],
                        "STD": parsed["STD"],
                        "APC": parsed["APC"],
                        "GM%": parsed["GM_PCT_RAW"],
                        "GM_RUPIAH": parsed["GM_RUPIAH"],
                    })
                else:
                    failed.append(kode)
                    last_err = res.get("error") or f"Status {res.get('status')}"
            except Exception as e:
                failed.append(kode)
                last_err = str(e)
            time.sleep(0.15)

        if rows_all:
            df_dp = pd.DataFrame(rows_all)
            st.session_state["df_dp"] = df_dp
            st.session_state["dp_meta"] = p2 if p1 == p2 else f"{p1}_sd_{p2}"
            info_gagal = f" | Gagal ({len(failed)}): {', '.join(failed)}" if failed else ""
            status_box.success(f"Selesai! Berhasil menarik {len(df_dp)}/{len(entries)} toko{info_gagal}.")
        else:
            status_box.error(f"Tidak ada data Daily Performance yang berhasil ditarik. Detail: {last_err}")

    if "df_dp" in st.session_state:
        df_dp = st.session_state["df_dp"]
        meta = st.session_state["dp_meta"]
        df_preview = df_dp.copy()
        df_preview["GM%"] = df_preview["GM%"] * 100
        st.dataframe(
            df_preview,
            use_container_width=True,
            column_config={
                "NET_SALES": st.column_config.NumberColumn("NET_SALES", format="Rp %d"),
                "SPD": st.column_config.NumberColumn("SPD", format="Rp %d"),
                "STD": st.column_config.NumberColumn("STD", format="%.2f"),
                "APC": st.column_config.NumberColumn("APC", format="Rp %d"),
                "GM%": st.column_config.NumberColumn("GM%", format="%.2f%%"),
                "GM_RUPIAH": st.column_config.NumberColumn("GM_RUPIAH", format="Rp %d"),
            },
        )
        dp_formats = {
            "NET_SALES": "#,##0",
            "SPD": "#,##0",
            "STD": "#,##0.00",
            "APC": "#,##0",
            "GM%": "0.00%",
            "GM_RUPIAH": "#,##0",
        }
        st.download_button(
            "📥 Download Excel All 21 Toko (.xlsx)",
            data=df_to_excel_bytes(df_dp, "Daily_Perf_21_Toko", dp_formats),
            file_name=f"Daily_Performance_21Toko_{meta}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
