import streamlit as st
import pandas as pd
import io
from akuntansi import (
    build_buku_besar, build_neraca_saldo, build_kertas_kerja,
    build_laporan, build_jurnal_penutup, ACCOUNT_CODES, get_account_type
)
from export_excel import (
    export_jurnal, export_buku_besar, export_neraca_saldo,
    export_penyesuaian, export_kertas_kerja, export_laporan, export_jurnal_penutup
)

st.set_page_config(page_title="Sistem Akuntansi", page_icon="📒",
                   layout="wide", initial_sidebar_state="expanded")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@300;400;500;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap');
html, body, [class*="css"] { font-family: 'IBM Plex Sans', sans-serif; }
.stApp { background: #0f1117; }
section[data-testid="stSidebar"] { background: #1a1d27 !important; border-right: 1px solid #2e3347; }
div[data-testid="metric-container"] { background: #1a1d27; border: 1px solid #2e3347; border-radius: 8px; padding: 12px; }
.stButton > button { background: #4f8ef7; color: white; border: none; border-radius: 8px; font-weight: 600; font-size: 13px; }
.stButton > button:hover { background: #3a7bf0; }
.stDownloadButton > button { background: #1a1d27 !important; color: #8b91a8 !important; border: 1px solid #2e3347 !important; border-radius: 8px !important; font-size: 13px !important; }
.stDownloadButton > button:hover { color: #e8eaf0 !important; border-color: #4f8ef7 !important; }
h1 { color: #e8eaf0 !important; font-size: 24px !important; font-weight: 700 !important; }
h3 { color: #8b91a8 !important; font-size: 13px !important; font-weight: 600 !important; text-transform: uppercase; letter-spacing: 1px; }
.tbl-title { text-align: center; padding: 12px 0 8px 0; border-bottom: 1px solid #2e3347; margin-bottom: 12px; }
.tbl-title-main { font-size: 15px; font-weight: 700; color: #e8eaf0; }
.tbl-title-sub  { font-size: 13px; color: #8b91a8; margin-top: 2px; }
</style>
""", unsafe_allow_html=True)

# ── Session State ──────────────────────────────────────────────────────────
def init_state():
    defaults = {
        "perusahaan": {}, "opening_balances": {},
        "jurnal": [], "jurnal_penyesuaian": [],
        "setup_done": False, "active_page": "setup",
        "jurnal_form_key": 0, "ajp_form_key": 0,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()

AKUN_LIST = list(ACCOUNT_CODES.keys()) + [
    "Piutang Bunga", "Utang Asuransi", "Pendapatan Bunga",
    "Beban Air, Listrik dan Telepon",
]

# ── Helpers ────────────────────────────────────────────────────────────────
def get_currency():
    return st.session_state.perusahaan.get("currency", "IDR")

def fmt(n, currency=None):
    if currency is None: currency = get_currency()
    if not n or n == 0: return ""
    try: v = float(n)
    except Exception: return str(n)
    return f"$ {v:,.2f}" if currency == "USD" else f"Rp {v:,.0f}"

def tbl_header(nama, bagian, periode):
    st.markdown(
        f'<div class="tbl-title">'
        f'<div class="tbl-title-main">{nama}</div>'
        f'<div class="tbl-title-sub">{bagian}</div>'
        f'<div class="tbl-title-sub">{periode}</div>'
        f'</div>', unsafe_allow_html=True)

def xls_btn(data_bytes, filename, label="📥 Export Excel"):
    st.download_button(label=label, data=data_bytes, file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

def get_bb(with_ajp=False):
    return build_buku_besar(
        st.session_state.jurnal,
        st.session_state.jurnal_penyesuaian if with_ajp else None,
        st.session_state.opening_balances or None)

def get_ns():
    return build_neraca_saldo(get_bb())

def get_kk():
    return build_kertas_kerja(get_ns(), st.session_state.jurnal_penyesuaian)

def get_laporan():
    p = st.session_state.perusahaan
    return build_laporan(get_kk(), p["nama"], p["pemilik"], p["periode"])

def entry_form(prefix, fk, n_key):
    """Render baris debit/kredit input, return list entries."""
    n = st.number_input(f"Jumlah baris", 1, 10, 1, key=f"{prefix}_n_{fk}")
    entries = []
    for i in range(int(n)):
        c1, c2 = st.columns([2,1])
        with c1: acc = st.selectbox(f"Akun {i+1}", [""]+AKUN_LIST, key=f"{prefix}_acc_{i}_{fk}")
        with c2: amt = st.number_input(f"Jumlah {i+1}", min_value=0.0,
                                       key=f"{prefix}_amt_{i}_{fk}", format="%.0f")
        if acc and amt > 0:
            entries.append({"akun": acc, "jumlah": amt})
    return entries

def nav_btn(label, target_page):
    """Tombol navigasi ke halaman berikutnya."""
    if st.button(label, type="primary"):
        st.session_state.active_page = target_page
        st.rerun()

def jurnal_table(jurnal_list, cur, ref_label="JU"):
    """Build dataframe rows dari list jurnal entries."""
    rows = []
    for e in jurnal_list:
        first = True
        for item in e["debit_entries"]:
            rows.append({"Tgl": e["tanggal"] if first else "",
                         "Nama Akun": item["akun"], "Ref": ref_label,
                         f"Debit ({cur})": fmt(item["jumlah"]), f"Kredit ({cur})": ""})
            first = False
        for item in e["kredit_entries"]:
            rows.append({"Tgl": "", "Nama Akun": "    "+item["akun"], "Ref": ref_label,
                         f"Debit ({cur})": "", f"Kredit ({cur})": fmt(item["jumlah"])})
    return rows

# ── SIDEBAR ────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 📒 AccSys")
    st.markdown("**Sistem Akuntansi Perusahaan Jasa**")
    st.divider()

    pages = {
        "⚙️ Setup Perusahaan":      "setup",
        "1️⃣ Jurnal Umum":           "jurnal",
        "2️⃣ Buku Besar":            "buku_besar",
        "3️⃣ Neraca Saldo":          "neraca_saldo",
        "4️⃣ Jurnal Penyesuaian":    "penyesuaian",
        "5️⃣ Kertas Kerja":          "kertas_kerja",
        "6️⃣ Laporan Keuangan":      "laporan",
        "7️⃣ Jurnal Penutup":        "jurnal_penutup",
    }
    page_labels = list(pages.keys())
    page_values = list(pages.values())
    default_idx = page_values.index(st.session_state.active_page) \
                  if st.session_state.active_page in page_values else 0
    page   = st.radio("Nav", page_labels, index=default_idx, label_visibility="collapsed")
    active = pages[page]
    st.session_state.active_page = active

    st.divider()
    if st.session_state.setup_done:
        p = st.session_state.perusahaan
        st.caption(f"**{p['nama']}**")
        st.caption(f"Pemilik: {p['pemilik']}")
        st.caption(f"Periode: {p['periode']}")
        cur = p.get("currency","IDR")
        st.caption(f"Mata Uang: **{cur} ({'$' if cur=='USD' else 'Rp'})**")
        st.caption(f"Jurnal: {len(st.session_state.jurnal)} entri")
        st.caption(f"AJP: {len(st.session_state.jurnal_penyesuaian)} entri")

    st.divider()
    if st.button("🔄 Reset Semua Data"):
        for k in list(st.session_state.keys()): del st.session_state[k]
        init_state(); st.rerun()

# ══════════════════════════════════════════════════════════════════════════
# 0. SETUP
# ══════════════════════════════════════════════════════════════════════════
if active == "setup":
    st.title("⚙️ Setup Perusahaan")
    st.caption("Isi data perusahaan sebelum memulai siklus akuntansi")

    # ── Inisialisasi ob_rows dari opening_balances yang tersimpan ──────────
    # ob_rows = list of {"akun": str, "debit": float, "kredit": float}
    if "ob_rows" not in st.session_state:
        ob = st.session_state.opening_balances
        if ob:
            st.session_state.ob_rows = [
                {"akun": akun, "debit": v.get("debit", 0), "kredit": v.get("kredit", 0)}
                for akun, v in ob.items()
            ]
        else:
            st.session_state.ob_rows = []

    # ── Form info perusahaan (di dalam st.form) ────────────────────────────
    with st.form("form_setup"):
        c1, c2 = st.columns(2)
        with c1:
            nama    = st.text_input("Nama Perusahaan", placeholder="cth: Service Mesin Cuci Amir",
                                    value=st.session_state.perusahaan.get("nama",""))
            periode = st.text_input("Periode", placeholder="cth: April 2008",
                                    value=st.session_state.perusahaan.get("periode",""))
        with c2:
            pemilik = st.text_input("Nama Pemilik", placeholder="cth: Tuan Amir Makmur",
                                    value=st.session_state.perusahaan.get("pemilik",""))
            jenis   = st.text_input("Jenis Usaha", placeholder="cth: Perusahaan Jasa",
                                    value=st.session_state.perusahaan.get("jenis",""))

        currency = st.selectbox("Mata Uang",
            ["IDR — Rupiah (Rp)", "USD — Dollar ($)"],
            index=0 if st.session_state.perusahaan.get("currency","IDR")=="IDR" else 1)

        submitted = st.form_submit_button("💾 Simpan & Lanjut ke Jurnal Umum →",
                                          use_container_width=True)

    # ── Saldo Awal — di LUAR form biar bisa tambah/hapus baris dinamis ─────
    st.markdown("---")
    st.markdown("#### Saldo Awal (Opsional)")
    st.info("💡 Isi jika ada neraca saldo dari periode sebelumnya. Kosongkan jika perusahaan baru.")

    # Header kolom
    if st.session_state.ob_rows:
        hc1, hc2, hc3, hc4 = st.columns([3, 2, 2, 0.5])
        hc1.markdown("<small style='color:#5a6080; font-weight:600;'>NAMA AKUN</small>", unsafe_allow_html=True)
        hc2.markdown("<small style='color:#5a6080; font-weight:600;'>DEBIT</small>",     unsafe_allow_html=True)
        hc3.markdown("<small style='color:#5a6080; font-weight:600;'>KREDIT</small>",    unsafe_allow_html=True)

    # Render baris saldo awal
    to_delete = None
    for i, row in enumerate(st.session_state.ob_rows):
        c1, c2, c3, c4 = st.columns([3, 2, 2, 0.5])
        with c1:
            row["akun"]   = st.text_input(f"Akun", value=row["akun"],
                                           placeholder="cth: Kas", key=f"ob_acc_{i}",
                                           label_visibility="collapsed")
        with c2:
            row["debit"]  = st.number_input(f"Debit", value=float(row["debit"]),
                                             min_value=0.0, key=f"ob_d_{i}", format="%.0f",
                                             label_visibility="collapsed")
        with c3:
            row["kredit"] = st.number_input(f"Kredit", value=float(row["kredit"]),
                                             min_value=0.0, key=f"ob_k_{i}", format="%.0f",
                                             label_visibility="collapsed")
        with c4:
            if st.button("✕", key=f"ob_del_{i}", help="Hapus baris ini"):
                to_delete = i

    # Hapus baris yang diklik
    if to_delete is not None:
        st.session_state.ob_rows.pop(to_delete)
        st.rerun()

    # Tombol tambah baris
    if st.button("+ Tambah Akun Saldo Awal"):
        st.session_state.ob_rows.append({"akun": "", "debit": 0.0, "kredit": 0.0})
        st.rerun()

    # Ringkasan saldo tersimpan
    if st.session_state.opening_balances:
        n = len(st.session_state.opening_balances)
        st.success(f"✓ {n} akun saldo awal tersimpan — akan ikut terbawa ke Buku Besar & Neraca Saldo")

    # ── Proses simpan ──────────────────────────────────────────────────────
    if submitted:
        if not nama or not pemilik or not periode:
            st.error("Nama perusahaan, pemilik, dan periode wajib diisi!")
        else:
            cur_code = "USD" if "USD" in currency else "IDR"
            st.session_state.perusahaan = {
                "nama": nama, "pemilik": pemilik,
                "periode": periode, "jenis": jenis, "currency": cur_code
            }
            # Simpan saldo awal dari ob_rows
            st.session_state.opening_balances = {
                row["akun"]: {"debit": row["debit"], "kredit": row["kredit"]}
                for row in st.session_state.ob_rows
                if row["akun"].strip()
            }
            # Reset ob_rows agar sync ulang dari opening_balances
            del st.session_state["ob_rows"]
            st.session_state.setup_done  = True
            st.session_state.active_page = "jurnal"
            st.rerun()

    # Info data tersimpan
    if st.session_state.setup_done:
        p = st.session_state.perusahaan
        st.markdown("---")
        st.markdown(
            f"✅ **{p['nama']}** · {p['pemilik']} · {p['periode']} · "
            f"**{p.get('currency','IDR')}**"
            + (f" · Saldo Awal: **{len(st.session_state.opening_balances)} akun**"
               if st.session_state.opening_balances else "")
        )
        if st.button("→ Lanjut ke Jurnal Umum", type="primary"):
            st.session_state.active_page = "jurnal"
            st.rerun()

# ══════════════════════════════════════════════════════════════════════════
# 1. JURNAL UMUM
# ══════════════════════════════════════════════════════════════════════════
elif active == "jurnal":
    if not st.session_state.setup_done:
        st.warning("⚠️ Selesaikan Setup dulu!"); st.stop()

    p, cur = st.session_state.perusahaan, get_currency()
    st.title("📒 Jurnal Umum")
    st.caption(f"{p['nama']} · {p['periode']}")

    fk = st.session_state.jurnal_form_key
    with st.expander("➕ Tambah Transaksi Baru", expanded=True):
        tgl = st.text_input("Tanggal", placeholder="cth: 01 April 2008", key=f"j_tgl_{fk}")
        col_d, col_k = st.columns(2)
        with col_d:
            st.markdown("**▲ DEBIT**")
            debit_entries = entry_form("d", fk, "n_d")
        with col_k:
            st.markdown("**▼ KREDIT**")
            kredit_entries = entry_form("k", fk, "n_k")

        total_d = sum(e["jumlah"] for e in debit_entries)
        total_k = sum(e["jumlah"] for e in kredit_entries)
        balance_ok = abs(total_d-total_k) < 0.01 and total_d > 0

        c1,c2,c3 = st.columns(3)
        c1.metric("Total Debit",  fmt(total_d))
        c2.metric("Total Kredit", fmt(total_k))
        c3.metric("Status", "✅ Balance" if balance_ok else
                  ("⚠️ Belum input" if total_d==0 else f"❌ Selisih {fmt(abs(total_d-total_k))}"))

        if st.button("➕ Tambah ke Jurnal", disabled=not balance_ok, use_container_width=True):
            st.session_state.jurnal.append({
                "id": len(st.session_state.jurnal),
                "tanggal": tgl, "keterangan": "",
                "debit_entries": debit_entries, "kredit_entries": kredit_entries})
            st.session_state.jurnal_form_key += 1
            st.success("✅ Transaksi ditambahkan!"); st.rerun()

    st.markdown(f"### Daftar Transaksi ({len(st.session_state.jurnal)} entri)")
    if not st.session_state.jurnal:
        st.info("Belum ada transaksi.")
    else:
        tbl_header(p["nama"], "Jurnal Umum / General Journal", f"Per {p['periode']}")
        rows = jurnal_table(st.session_state.jurnal, cur)
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
        total_all = sum(i["jumlah"] for e in st.session_state.jurnal for i in e["debit_entries"])
        c1,c2 = st.columns(2)
        c1.metric("Total Debit", fmt(total_all)); c2.metric("Total Kredit", fmt(total_all))

        # Tombol navigasi ke buku besar
        st.divider()
        c1, c2 = st.columns([3,1])
        with c1:
            b = export_jurnal(st.session_state.jurnal, p, cur)
            xls_btn(b, f"Jurnal_Umum_{p['periode'].replace(' ','_')}.xlsx")
        with c2:
            nav_btn("→ Posting ke Buku Besar", "buku_besar")
        st.divider()
        with st.expander("🗑️ Hapus Transaksi Tertentu"):
            for i, e in enumerate(st.session_state.jurnal):
                desc = f"{e['tanggal']} | D: {', '.join(x['akun'] for x in e['debit_entries'])}"
                if st.button(f"✕ {desc[:80]}", key=f"del_j_{i}"):
                    st.session_state.jurnal.pop(i); st.rerun()
        if st.button("🗑️ Hapus Semua Jurnal"):
            st.session_state.jurnal = []; st.rerun()

# ══════════════════════════════════════════════════════════════════════════
# 2. BUKU BESAR
# ══════════════════════════════════════════════════════════════════════════
elif active == "buku_besar":
    if not st.session_state.jurnal:
        st.warning("⚠️ Input Jurnal Umum dulu!"); st.stop()

    p, cur = st.session_state.perusahaan, get_currency()
    st.title("📚 Buku Besar")
    st.caption(f"{p['nama']} · {p['periode']}")

    bb = get_bb(with_ajp=True)
    c1, c2 = st.columns([3,1])
    with c1:
        b = export_buku_besar(bb, p, cur)
        xls_btn(b, f"Buku_Besar_{p['periode'].replace(' ','_')}.xlsx")
    with c2:
        nav_btn("→ Neraca Saldo", "neraca_saldo")
    st.divider()

    selected = st.multiselect("Filter Akun (kosong = semua)", list(bb.keys()))
    show = selected if selected else list(bb.keys())

    for akun in show:
        rows = bb[akun]
        last = rows[-1]
        sd, sk = last.get("saldo_d") or 0, last.get("saldo_k") or 0
        saldo_str = f"{fmt(sd or sk)} ({'D' if sd else 'K'})"
        with st.expander(f"📄 {akun}  —  Saldo: {saldo_str}", expanded=True):
            tbl_header(p["nama"], f"Buku Besar — {akun}", f"Per {p['periode']}")
            df_rows = [{"Tgl": r["tanggal"], "Keterangan": r["keterangan"],
                        "Ref": r.get("source",""),
                        f"Debit ({cur})":   fmt(r.get("debit"))   if r.get("debit")   else "",
                        f"Kredit ({cur})":  fmt(r.get("kredit"))  if r.get("kredit")  else "",
                        f"Saldo D ({cur})": fmt(r.get("saldo_d")) if r.get("saldo_d") else "",
                        f"Saldo K ({cur})": fmt(r.get("saldo_k")) if r.get("saldo_k") else ""}
                       for r in rows]
            st.dataframe(pd.DataFrame(df_rows), use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════
# 3. NERACA SALDO
# ══════════════════════════════════════════════════════════════════════════
elif active == "neraca_saldo":
    if not st.session_state.jurnal:
        st.warning("⚠️ Input Jurnal Umum dulu!"); st.stop()

    p, cur = st.session_state.perusahaan, get_currency()
    st.title("⚖️ Neraca Saldo")
    st.caption(f"{p['nama']} · Per {p['periode']}")

    ns = get_ns()
    total_d = sum(r["debit"]  for r in ns)
    total_k = sum(r["kredit"] for r in ns)
    balance = abs(total_d - total_k) < 0.01

    c1,c2,c3 = st.columns(3)
    c1.metric("Total Debit",  fmt(total_d))
    c2.metric("Total Kredit", fmt(total_k))
    c3.metric("Status", "✅ Balance" if balance else "❌ Tidak Balance")

    c1, c2 = st.columns([3,1])
    with c1:
        b = export_neraca_saldo(ns, p, cur)
        xls_btn(b, f"Neraca_Saldo_{p['periode'].replace(' ','_')}.xlsx")
    with c2:
        nav_btn("→ Jurnal Penyesuaian", "penyesuaian")
    st.divider()

    tbl_header(p["nama"], "Neraca Saldo / Trial Balance", f"Per {p['periode']}")
    rows = [{"No. Rek": r["kode"], "Nama Akun": r["akun"],
             f"Debit ({cur})":  fmt(r["debit"])  if r["debit"]  else "",
             f"Kredit ({cur})": fmt(r["kredit"]) if r["kredit"] else ""}
            for r in ns]
    rows.append({"No. Rek":"","Nama Akun":"T O T A L",
                 f"Debit ({cur})": fmt(total_d), f"Kredit ({cur})": fmt(total_k)})
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════
# 4. JURNAL PENYESUAIAN
# ══════════════════════════════════════════════════════════════════════════
elif active == "penyesuaian":
    if not st.session_state.jurnal:
        st.warning("⚠️ Input Jurnal Umum dulu!"); st.stop()

    p, cur = st.session_state.perusahaan, get_currency()
    st.title("🔧 Jurnal Penyesuaian (AJP)")
    st.caption(f"{p['nama']} · {p['periode']}")

    st.info("""**Panduan jenis penyesuaian:**
- **Perlengkapan terpakai** → D: Beban Perlengkapan | K: Perlengkapan
- **Beban dibayar dimuka** → D: Beban Sewa/Iklan/Asuransi | K: …Dibayar Dimuka
- **Pendapatan diterima dimuka** → D: Pendapatan Diterima Dimuka | K: Pendapatan …
- **Beban masih harus dibayar** → D: Beban … | K: Utang …
- **Penyusutan aset tetap** → D: Beban Penyusutan … | K: Akumulasi Penyusutan …""")

    fk = st.session_state.ajp_form_key
    with st.expander("➕ Tambah Jurnal Penyesuaian", expanded=True):
        tgl = st.text_input("Tanggal", placeholder="cth: 30 April 2008", key=f"ajp_tgl_{fk}")
        ket = st.text_input("Keterangan / Jenis Penyesuaian", key=f"ajp_ket_{fk}")
        col_d, col_k = st.columns(2)
        with col_d:
            st.markdown("**▲ DEBIT**")
            ajp_debit = entry_form("ajp_d", fk, "n_ajp_d")
        with col_k:
            st.markdown("**▼ KREDIT**")
            ajp_kredit = entry_form("ajp_k", fk, "n_ajp_k")

        total_d = sum(e["jumlah"] for e in ajp_debit)
        total_k = sum(e["jumlah"] for e in ajp_kredit)
        balance_ok = abs(total_d-total_k) < 0.01 and total_d > 0

        c1,c2,c3 = st.columns(3)
        c1.metric("Debit",  fmt(total_d))
        c2.metric("Kredit", fmt(total_k))
        c3.metric("Status", "✅ Balance" if balance_ok else
                  ("⚠️ Belum input" if total_d==0 else f"❌ Selisih {fmt(abs(total_d-total_k))}"))

        if st.button("➕ Tambah AJP", disabled=not balance_ok, use_container_width=True):
            st.session_state.jurnal_penyesuaian.append({
                "id": len(st.session_state.jurnal_penyesuaian),
                "tanggal": tgl, "keterangan": ket,
                "debit_entries": ajp_debit, "kredit_entries": ajp_kredit})
            st.session_state.ajp_form_key += 1
            st.success("✅ AJP ditambahkan!"); st.rerun()

    st.markdown(f"### Daftar AJP ({len(st.session_state.jurnal_penyesuaian)} entri)")
    if not st.session_state.jurnal_penyesuaian:
        st.info("Belum ada jurnal penyesuaian.")
    else:
        tbl_header(p["nama"], "Ayat Jurnal Penyesuaian / Adjusting Journal Entries", f"Per {p['periode']}")
        rows = jurnal_table(st.session_state.jurnal_penyesuaian, cur, ref_label="AJP")
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

        c1, c2 = st.columns([3,1])
        with c1:
            b = export_penyesuaian(st.session_state.jurnal_penyesuaian, p, cur)
            xls_btn(b, f"Jurnal_Penyesuaian_{p['periode'].replace(' ','_')}.xlsx")
        with c2:
            nav_btn("→ Kertas Kerja", "kertas_kerja")
        st.divider()
        with st.expander("🗑️ Hapus AJP Tertentu"):
            for i, e in enumerate(st.session_state.jurnal_penyesuaian):
                desc = f"{e['tanggal']} | {e.get('keterangan','')}"
                if st.button(f"✕ {desc[:80]}", key=f"del_ajp_{i}"):
                    st.session_state.jurnal_penyesuaian.pop(i); st.rerun()

# ══════════════════════════════════════════════════════════════════════════
# 5. KERTAS KERJA
# ══════════════════════════════════════════════════════════════════════════
elif active == "kertas_kerja":
    if not st.session_state.jurnal:
        st.warning("⚠️ Input Jurnal Umum dulu!"); st.stop()

    p, cur = st.session_state.perusahaan, get_currency()
    st.title("📋 Kertas Kerja (Worksheet)")
    st.caption(f"{p['nama']} · Per {p['periode']}")

    kk    = get_kk()
    total = {k: sum(r[k] for r in kk)
             for k in ["ns_d","ns_k","ajp_d","ajp_k","nsd_d","nsd_k","lr_d","lr_k","ner_d","ner_k"]}
    laba  = total["lr_k"] - total["lr_d"]

    if laba >= 0:
        st.success(f"✅ Laba Bersih: {fmt(laba)}")
    else:
        st.error(f"❌ Rugi Bersih: {fmt(abs(laba))}")

    c1, c2 = st.columns([3,1])
    with c1:
        b = export_kertas_kerja(kk, p, laba, cur)
        xls_btn(b, f"Kertas_Kerja_{p['periode'].replace(' ','_')}.xlsx")
    with c2:
        nav_btn("→ Laporan Keuangan", "laporan")
    st.divider()

    tbl_header(p["nama"], "Kertas Kerja (Worksheet)", f"Per {p['periode']}")

    rows = []
    for r in kk:
        rows.append({
            "No": r["kode"], "Keterangan": r["akun"],
            "NS D": fmt(r["ns_d"]) if r["ns_d"] else "",
            "NS K": fmt(r["ns_k"]) if r["ns_k"] else "",
            "AJP D": fmt(r["ajp_d"]) if r["ajp_d"] else "",
            "AJP K": fmt(r["ajp_k"]) if r["ajp_k"] else "",
            "NSD D": fmt(r["nsd_d"]) if r["nsd_d"] else "",
            "NSD K": fmt(r["nsd_k"]) if r["nsd_k"] else "",
            "L/R D": fmt(r["lr_d"]) if r["lr_d"] else "",
            "L/R K": fmt(r["lr_k"]) if r["lr_k"] else "",
            "Neraca D": fmt(r["ner_d"]) if r["ner_d"] else "",
            "Neraca K": fmt(r["ner_k"]) if r["ner_k"] else "",
        })
    # Baris laba/rugi
    if laba >= 0:
        rows.append({"No":"","Keterangan":"Laba Bersih","NS D":"","NS K":"",
                     "AJP D":"","AJP K":"","NSD D":"","NSD K":"",
                     "L/R D": fmt(laba),"L/R K":"","Neraca D":"","Neraca K": fmt(laba)})
    else:
        rows.append({"No":"","Keterangan":"Rugi Bersih","NS D":"","NS K":"",
                     "AJP D":"","AJP K":"","NSD D":"","NSD K":"",
                     "L/R D":"","L/R K": fmt(abs(laba)),
                     "Neraca D": fmt(abs(laba)),"Neraca K":""})
    # Baris total
    rows.append({"No":"","Keterangan":"T O T A L",
                 "NS D": fmt(total["ns_d"]),  "NS K": fmt(total["ns_k"]),
                 "AJP D":fmt(total["ajp_d"]), "AJP K":fmt(total["ajp_k"]),
                 "NSD D":fmt(total["nsd_d"]), "NSD K":fmt(total["nsd_k"]),
                 "L/R D": fmt(total["lr_d"]+(laba if laba>0 else 0)),
                 "L/R K": fmt(total["lr_k"]),
                 "Neraca D": fmt(total["ner_d"]),
                 "Neraca K": fmt(total["ner_k"]+(laba if laba>0 else 0))})

    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════
# 6. LAPORAN KEUANGAN
# ══════════════════════════════════════════════════════════════════════════
elif active == "laporan":
    if not st.session_state.jurnal:
        st.warning("⚠️ Input Jurnal Umum dulu!"); st.stop()

    p, cur = st.session_state.perusahaan, get_currency()
    st.title("📊 Laporan Keuangan")
    st.caption(f"{p['nama']} · {p['periode']}")

    lap = get_laporan()
    lr  = lap["laba_rugi"]
    pm  = lap["perubahan_modal"]
    ner = lap["neraca"]

    c1, c2 = st.columns([3,1])
    with c1:
        b = export_laporan(lap, cur)
        xls_btn(b, f"Laporan_Keuangan_{p['periode'].replace(' ','_')}.xlsx")
    with c2:
        nav_btn("→ Jurnal Penutup", "jurnal_penutup")
    st.divider()

    tab1, tab2, tab3 = st.tabs(["📈 Laba Rugi", "📉 Perubahan Modal", "🏦 Neraca"])

    # ── Laba Rugi ──
    with tab1:
        tbl_header(p["nama"], "Laporan Laba Rugi / Income Statement",
                   f"Periode yang Berakhir {p['periode']}")
        st.markdown("**PENDAPATAN**")
        for akun, jml in lr["pendapatan"]:
            c1,c2 = st.columns([4,1]); c1.write(f"　{akun}"); c2.write(fmt(jml))
        c1,c2 = st.columns([4,1])
        c1.markdown("**Total Pendapatan**"); c2.markdown(f"**{fmt(lr['total_pendapatan'])}**")
        st.divider()
        st.markdown("**BEBAN USAHA**")
        for akun, jml in lr["beban"]:
            c1,c2 = st.columns([4,1]); c1.write(f"　{akun}"); c2.write(fmt(jml))
        c1,c2 = st.columns([4,1])
        c1.markdown("**Total Beban**"); c2.markdown(f"**{fmt(lr['total_beban'])}**")
        st.divider()
        if lr["laba_bersih"] >= 0:
            st.success(f"**LABA BERSIH: {fmt(lr['laba_bersih'])}**")
        else:
            st.error(f"**RUGI BERSIH: {fmt(abs(lr['laba_bersih']))}**")

    # ── Perubahan Modal ──
    with tab2:
        tbl_header(p["nama"], "Laporan Perubahan Modal", p["periode"])
        c1,c2 = st.columns([4,1])
        c1.write(f"Modal Awal {lap['nama_pemilik']}"); c2.write(fmt(pm["modal_awal"]))
        lbl = "(+) Laba Bersih" if pm["laba_bersih"]>=0 else "(-) Rugi Bersih"
        c1,c2 = st.columns([4,1]); c1.write(f"　{lbl}"); c2.write(fmt(abs(pm["laba_bersih"])))
        if pm["prive"] > 0:
            c1,c2 = st.columns([4,1])
            c1.write(f"　(-) Prive {lap['nama_pemilik']}"); c2.write(fmt(pm["prive"]))
        st.divider()
        c1,c2 = st.columns([4,1])
        c1.markdown("**Modal Akhir**"); c2.markdown(f"**{fmt(pm['modal_akhir'])}**")

    # ── Neraca ──
    with tab3:
        tbl_header(p["nama"], "Neraca / Balance Sheet", f"Per {p['periode']}")
        col_a, col_b = st.columns(2)
        with col_a:
            st.markdown("**HARTA (ASSETS)**")
            total_a = 0
            for akun, jml in ner["assets"]:
                c1,c2 = st.columns([3,1]); c1.write(f"　{akun}"); c2.write(fmt(jml)); total_a+=jml
            for akun, jml in ner["contra_assets"]:
                c1,c2 = st.columns([3,1]); c1.write(f"　({akun})"); c2.write(f"({fmt(jml)})"); total_a-=jml
            st.divider()
            st.markdown(f"**Total Harta: {fmt(total_a)}**")
        with col_b:
            st.markdown("**KEWAJIBAN**")
            total_l = 0
            for akun, jml in ner["liabilities"]:
                c1,c2 = st.columns([3,1]); c1.write(f"　{akun}"); c2.write(fmt(jml)); total_l+=jml
            st.markdown("**MODAL**")
            c1,c2 = st.columns([3,1])
            c1.write(f"　Modal {lap['nama_pemilik']}"); c2.write(fmt(ner["modal_akhir"]))
            st.divider()
            st.markdown(f"**Total K+Modal: {fmt(total_l+ner['modal_akhir'])}**")

# ══════════════════════════════════════════════════════════════════════════
# 7. JURNAL PENUTUP
# ══════════════════════════════════════════════════════════════════════════
elif active == "jurnal_penutup":
    if not st.session_state.jurnal:
        st.warning("⚠️ Input Jurnal Umum dulu!"); st.stop()

    p, cur = st.session_state.perusahaan, get_currency()
    st.title("🔒 Jurnal Penutup")
    st.caption(f"{p['nama']} · {p['periode']}")

    st.info("""**Urutan Jurnal Penutup:**
1️⃣ Tutup Pendapatan → Ikhtisar Laba Rugi
2️⃣ Tutup Beban → Ikhtisar Laba Rugi
3️⃣ Tutup Ikhtisar L/R → Modal
4️⃣ Tutup Prive → Modal""")

    lap = get_laporan()
    jp  = build_jurnal_penutup(lap, p["periode"])

    c1, c2 = st.columns([3,1])
    with c1:
        b = export_jurnal_penutup(jp, p, cur)
        xls_btn(b, f"Jurnal_Penutup_{p['periode'].replace(' ','_')}.xlsx")
    with c2:
        if st.button("⟳ Mulai Periode Baru"):
            for k in list(st.session_state.keys()): del st.session_state[k]
            init_state(); st.rerun()
    st.divider()

    tbl_header(p["nama"], "Jurnal Penutup / Closing Entries", p["periode"])

    rows = []
    total_d = total_k = 0
    for i, e in enumerate(jp):
        ref = f"JP{i+1}"
        first = True
        for item in e["debit_entries"]:
            rows.append({"Tgl": e["tanggal"] if first else "",
                         "Nama Akun": item["akun"], "Ref": ref,
                         f"Debit ({cur})": fmt(item["jumlah"]), f"Kredit ({cur})": ""})
            total_d += item["jumlah"]; first = False
        for item in e["kredit_entries"]:
            rows.append({"Tgl":"","Nama Akun":"    "+item["akun"],"Ref":ref,
                         f"Debit ({cur})":"", f"Kredit ({cur})": fmt(item["jumlah"])})
            total_k += item["jumlah"]

    rows.append({"Tgl":"","Nama Akun":"T O T A L","Ref":"",
                 f"Debit ({cur})": fmt(total_d), f"Kredit ({cur})": fmt(total_k)})
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    st.success("✅ Siklus Akuntansi Selesai! Semua akun nominal telah ditutup.")
