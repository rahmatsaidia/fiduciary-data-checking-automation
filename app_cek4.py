import streamlit as st
import os
import re
from io import BytesIO
from datetime import datetime

import pandas as pd
import concurrent.futures
from concurrent.futures import FIRST_COMPLETED

# ===================== PDF READER =====================
try:
    from pypdf import PdfReader
except Exception:
    try:
        from PyPDF2 import PdfReader
    except Exception:
        PdfReader = None

import pdfplumber  # fallback

# ===================== TANGGAL DARI NAMA FOLDER =====================
MONTH_MAP = {
    "JAN": 1, "JANUARI": 1,
    "FEB": 2, "FEBRUARI": 2,
    "MAR": 3, "MARET": 3,
    "APR": 4, "APRIL": 4,
    "MEI": 5,
    "JUN": 6, "JUNI": 6,
    "JUL": 7, "JULI": 7,
    "AGU": 8, "AGUSTUS": 8, "AUG": 8,
    "SEP": 9, "SEPT": 9, "SEPTEMBER": 9,
    "OKT": 10, "OKTOBER": 10, "OCT": 10,
    "NOV": 11, "NOVEMBER": 11,
    "DES": 12, "DESEMBER": 12, "DEC": 12, "DECEMBER": 12,
}

def parse_folder_date(folder_name: str):
    if not folder_name:
        return "", ""
    s = str(folder_name).upper().strip()
    m = re.search(r"\b(\d{1,2})\s*([A-Z]{3,9})\s*(\d{2,4})\b", s)
    if not m:
        return "", folder_name

    day = int(m.group(1))
    mon_txt = m.group(2).upper()
    yr_txt = m.group(3)

    if mon_txt not in MONTH_MAP:
        return "", folder_name

    month = MONTH_MAP[mon_txt]
    year = int(yr_txt)
    if year < 100:
        year += 2000

    try:
        dt = datetime(year, month, day)
        return dt.strftime("%Y-%m-%d"), f"{dt.day:02d} {mon_txt[:3]} {dt.year}"
    except:
        return "", folder_name

# ===================== EXCEL LOADER (AUTO PICK SHEET) =====================
def clean_excel_value(val):
    return str(val).replace(".0", "").strip()

def normalize_npp(val):
    return re.sub(r"\D", "", str(val)).strip()

def looks_like_npp(s: str) -> bool:
    return bool(re.fullmatch(r"\d{10}", str(s)))

def load_excel_dict(uploaded_excel) -> tuple[dict, str, pd.DataFrame]:
    xls = pd.ExcelFile(uploaded_excel)
    best_sheet, best_score, best_df = None, -1, None

    for sh in xls.sheet_names:
        uploaded_excel.seek(0)
        df_try = pd.read_excel(uploaded_excel, sheet_name=sh, dtype=str)
        if df_try.shape[1] < 2:
            continue

        col0 = df_try.iloc[:, 0].dropna().head(400).astype(str)
        npp_norm = col0.apply(normalize_npp)
        valid_cnt = npp_norm.apply(looks_like_npp).sum()

        score = valid_cnt * 10 + len(df_try)
        if score > best_score:
            best_score = score
            best_sheet = sh
            best_df = df_try

    if best_df is None:
        return {}, "", pd.DataFrame()

    excel_dict = {}
    for _, row in best_df.iterrows():
        npp_val = normalize_npp(row.iloc[0])
        fid_val = clean_excel_value(row.iloc[1]) if len(row) > 1 else ""
        if npp_val and looks_like_npp(npp_val):
            excel_dict[npp_val] = fid_val

    return excel_dict, best_sheet, best_df

# ===================== SCAN PDF PATHS (REKURSIF) =====================
def collect_pdf_paths(root_folder: str) -> list[str]:
    pdf_paths = []
    for root, _, files in os.walk(root_folder):
        for f in files:
            if f.lower().endswith(".pdf"):
                pdf_paths.append(os.path.join(root, f))
    return pdf_paths

# ===================== DIGITAL TEXT EXTRACTION =====================
def extract_text_pypdf(pdf_path: str, max_pages: int = 2) -> str:
    if PdfReader is None:
        return ""
    try:
        reader = PdfReader(pdf_path)
        parts = []
        for i, page in enumerate(reader.pages):
            if i >= max_pages:
                break
            t = page.extract_text() or ""
            if t.strip():
                parts.append(t)
        return "\n".join(parts).strip()
    except:
        return ""

def extract_text_pdfplumber(pdf_path: str, max_pages: int = 2) -> str:
    text = ""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for i, page in enumerate(pdf.pages):
                if i >= max_pages:
                    break
                t = page.extract_text()
                if t:
                    text += t + "\n"
    except:
        return ""
    return text.strip()

def extract_text_digital_fast(pdf_path: str, max_pages: int = 2) -> str:
    t = extract_text_pypdf(pdf_path, max_pages=max_pages)
    if t and len(t) >= 30:
        return t
    return extract_text_pdfplumber(pdf_path, max_pages=max_pages)

# ===================== NPP =====================
def extract_npp_from_filename(filename: str) -> str:
    hits = re.findall(r"\b\d{10}\b", filename)
    return hits[0] if hits else ""

# cari kandidat NPP di PDF (tahan spasi antar digit akibat extractor)
NPP_SPLIT_RE = re.compile(r"(?:\d[\s\.\-]*){10}")

def extract_npp_status(text: str, target_npp: str) -> tuple[str, str]:
    """
    Return: (npp_pdf_detected, status)
    status:
      - MATCH: target ada
      - MISMATCH: ada NPP lain tapi target tidak ada
      - NOT_FOUND: tidak ada NPP 10 digit sama sekali
    """
    if not text:
        return "", "NOT_FOUND"
    t = str(text)
    digits_only = re.sub(r"\D", "", t)

    if target_npp and target_npp in digits_only:
        return target_npp, "MATCH"

    # kumpulkan kandidat 10 digit dari bentuk ter-split / token
    cands = []

    # token rapat
    cands += re.findall(r"\b\d{10}\b", t)

    # token split (misal 5 0 0 0 4 9 8 3 3 8)
    for m in NPP_SPLIT_RE.findall(t):
        d = re.sub(r"\D", "", m)
        if len(d) == 10:
            cands.append(d)

    # dari digits_only (non-overlap)
    cands += re.findall(r"\d{10}", digits_only)

    # unique preserve order
    seen = set()
    uniq = []
    for c in cands:
        if c not in seen:
            seen.add(c)
            uniq.append(c)

    if not uniq:
        return "", "NOT_FOUND"

    # pilih kandidat paling sering muncul (biasanya NPP utama)
    best = max(uniq, key=lambda x: digits_only.count(x))
    return best, "MISMATCH"

# ===================== FIDUSIA / SERTIFIKAT =====================
def canon_alnum(s: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(s).upper())

def year_after_tahun(s: str) -> str:
    m = re.search(r"(?:TAHUN|THN)\s*(20\d{2})", str(s).upper())
    return m.group(1) if m else ""

def normalize_fidusia(wil: str, seri: str, year: str | None) -> str:
    w = re.sub(r"\D", "", str(wil))
    s = re.sub(r"\D", "", str(seri))
    if not w or not s:
        return ""
    if len(s) < 8:
        s = s.zfill(8)
    if year and re.fullmatch(r"20\d{2}", str(year)):
        return f"W{w}.{s}.AH.05.01 TAHUN {year}"
    return f"W{w}.{s}.AH.05.01"

# regex "rapi" (dengan/atau tanpa titik), termasuk kasus W9) . 0023...
PDF_FID_REGEX = re.compile(
    r"""(?ix)
    W\s*[\(\[]?\s*(?P<wil>\d{1,2})\s*[\)\]]?\s*[.\-\s]?\s*(?P<seri>\d{5,12})
    (?:\s*[.\-\s]?\s*AH\s*[.\-\s]?\s*(?P<kode>(?:0?5(?:\s*[.\-\s]?\s*0?1)?|0501|51))?)?
    \s*(?:TAHUN|THN)\s*(?P<year>20\d{2})
    """
)

# regex "nempel" (W + digits panjang tanpa pemisah)
PDF_FID_CONTIG = re.compile(
    r"""(?ix)
    W\s*[\(\[]?\s*(?P<digits>\d{7,13})\s*[\)\]]?
    .*?
    (?:TAHUN|THN)\s*(?P<year>20\d{2})
    """
)

def extract_pdf_fidusia_candidates(text: str) -> list[dict]:
    if not text:
        return []

    t = re.sub(r"\s+", " ", str(text)).strip()
    out = []

    # 1) ambil kandidat "rapi"
    for m in PDF_FID_REGEX.finditer(t):
        wil = m.group("wil")
        seri = m.group("seri")
        year = m.group("year")
        raw = re.sub(r"\s+", " ", m.group(0)).strip()
        norm = normalize_fidusia(wil, seri, year)
        if norm:
            seri_digits = re.sub(r"\D", "", seri)
            score = 1000 + (50 if len(seri_digits) == 8 else (20 - abs(len(seri_digits) - 8)))
            out.append({"raw": raw, "norm": norm, "canon": canon_alnum(norm), "score": score})

    # 2) kalau dot hilang total, coba kandidat "nempel" dan split 1 atau 2 digit wilayah
    for m in PDF_FID_CONTIG.finditer(t):
        digits = m.group("digits")
        year = m.group("year")
        raw = m.group(0)

        for wlen in (1, 2):
            if len(digits) <= wlen:
                continue
            wil = digits[:wlen]
            seri = digits[wlen:]
            if not (5 <= len(seri) <= 12):
                continue

            norm = normalize_fidusia(wil, seri, year)
            if not norm:
                continue

            # scoring heuristic:
            # prefer seri 8 digit, prefer wilayah 1 digit (lebih umum), tapi izinkan 2 digit
            score = 300
            score += 120 if len(seri) == 8 else (60 - abs(len(seri) - 8) * 5)
            score += 20 if wlen == 1 else 0
            out.append({"raw": raw.strip(), "norm": norm, "canon": canon_alnum(norm), "score": score})

    # urutkan
    out.sort(key=lambda x: x.get("score", 0), reverse=True)

    # unique by norm (biar rapi)
    seen = set()
    uniq = []
    for c in out:
        if c["norm"] not in seen:
            seen.add(c["norm"])
            uniq.append(c)
    return uniq

def extract_excel_fidusia_candidates(cell: str) -> list[dict]:
    s = str(cell).upper()
    y = year_after_tahun(s)

    candidates = {}

    for m in re.finditer(r"\bW\s*(\d{1,2})\s*[.\-\s]\s*(\d{5,12})\b", s):
        wil, seri = m.group(1), m.group(2)
        norm = normalize_fidusia(wil, seri, y)
        if norm:
            candidates[norm] = {"norm": norm, "canon": canon_alnum(norm)}

    for m in re.finditer(r"\bW\s*([0-9]{7,13})\b", s):
        digits = m.group(1)
        for wlen in (1, 2):
            if len(digits) <= wlen:
                continue
            wil = digits[:wlen]
            seri = digits[wlen:]
            if 5 <= len(seri) <= 12:
                norm = normalize_fidusia(wil, seri, y)
                if norm:
                    candidates[norm] = {"norm": norm, "canon": canon_alnum(norm)}

    return [{"norm": k, **v} for k, v in candidates.items()]

def match_fidusia(pdf_cands: list[dict], excel_cands: list[dict]) -> tuple[bool, str, dict, dict]:
    if not pdf_cands or not excel_cands:
        return False, "NO_DATA", (pdf_cands[0] if pdf_cands else {}), (excel_cands[0] if excel_cands else {})

    excel_by_norm = {c["norm"]: c for c in excel_cands}
    excel_by_canon = {c["canon"]: c for c in excel_cands}

    for pc in pdf_cands:
        if pc["norm"] in excel_by_norm:
            return True, "NORM_EXACT", pc, excel_by_norm[pc["norm"]]

    for pc in pdf_cands:
        if pc["canon"] in excel_by_canon:
            return True, "CANON_ALNUM", pc, excel_by_canon[pc["canon"]]

    return False, "NO_MATCH", pdf_cands[0], excel_cands[0]

# ===================== WORKER =====================
def process_one_pdf(args):
    full_path, excel_data, pages_first, pages_max = args
    filename = os.path.basename(full_path)
    folder_name = os.path.basename(os.path.dirname(full_path))
    iso_date, display_date = parse_folder_date(folder_name)

    target_npp = extract_npp_from_filename(filename)

    row = {
        "Tanggal ISO": iso_date or "",
        "Tanggal Folder": display_date or folder_name,
        "Folder": folder_name,
        "PDF_PATH": full_path,
        "Nama File": filename,

        "NPP_File": target_npp,
        "NPP_PDF_Detected": "",
        "NPP_Status": "",

        "Fidusia_Excel_Raw": "",
        "Fidusia_PDF_Raw": "",
        "Fidusia_PDF_Norm": "",
        "Match_Mode": "",

        "Status_Final": "",
        "Metode": "",
        "Detail": ""
    }

    if not target_npp:
        row["Status_Final"] = "ERROR_NPP_FILENAME"
        row["Detail"] = "Tidak ada 10 digit NPP di nama file"
        return row

    if target_npp not in excel_data:
        row["Status_Final"] = "TIDAK_ADA_DI_EXCEL"
        row["Detail"] = f"NPP {target_npp} tidak ditemukan di Excel"
        return row

    excel_cell = excel_data[target_npp]
    row["Fidusia_Excel_Raw"] = excel_cell
    excel_cands = extract_excel_fidusia_candidates(excel_cell)
    if not excel_cands:
        row["Status_Final"] = "ERROR_FIDUSIA_EXCEL"
        row["Detail"] = "Nomor fidusia di Excel tidak terbaca"
        return row

    # PASS 1
    text = extract_text_digital_fast(full_path, max_pages=pages_first)
    if not text:
        row["Metode"] = "DIGITAL_EMPTY"
        row["Status_Final"] = "UNREADABLE_SCAN_OR_IMAGE"
        row["Detail"] = "Tidak ada text digital (scan/foto). OCR dimatikan."
        return row

    npp_pdf, npp_status = extract_npp_status(text, target_npp)
    pdf_cands = extract_pdf_fidusia_candidates(text)

    # PASS 2 extend kalau belum dapat fidusia / atau npp masih NOT_FOUND/MISMATCH tapi ingin lebih yakin
    if pages_max > pages_first and (not pdf_cands or npp_status != "MATCH"):
        text2 = extract_text_digital_fast(full_path, max_pages=pages_max)
        if text2 and len(text2) > len(text):
            text = text2
            npp_pdf, npp_status = extract_npp_status(text, target_npp)
            pdf_cands = extract_pdf_fidusia_candidates(text)
        row["Metode"] = f"Digital({pages_first}->{pages_max})"
    else:
        row["Metode"] = f"Digital({pages_first})"

    row["NPP_PDF_Detected"] = npp_pdf
    row["NPP_Status"] = npp_status

    if not pdf_cands:
        # ada teks, tapi fidusia tidak ketemu
        if npp_status == "MATCH":
            row["Status_Final"] = "CEK MANUAL"
            row["Detail"] = "NPP match, tapi fidusia tidak ditemukan di text digital"
        elif npp_status == "MISMATCH":
            row["Status_Final"] = "NPP TIDAK SESUAI"
            row["Detail"] = f"NPP PDF={npp_pdf} berbeda dengan file={target_npp} | fidusia tidak ditemukan"
        else:
            row["Status_Final"] = "CEK MANUAL"
            row["Detail"] = "NPP tidak jelas + fidusia tidak ditemukan"
        return row

    ok_fid, mode, chosen_pdf, chosen_excel = match_fidusia(pdf_cands, excel_cands)
    row["Fidusia_PDF_Raw"] = chosen_pdf.get("raw", "")
    row["Fidusia_PDF_Norm"] = chosen_pdf.get("norm", "")
    row["Match_Mode"] = mode

    # ===== FINAL STATUS =====
    if npp_status == "MATCH" and ok_fid:
        row["Status_Final"] = "SESUAI"
        row["Detail"] = f"NPP MATCH + FIDUSIA MATCH ({mode})"
    elif npp_status == "MISMATCH" and ok_fid:
        row["Status_Final"] = "NPP TIDAK SESUAI"
        row["Detail"] = f"NPP PDF={npp_pdf} != NPP File={target_npp} | Fidusia match ({mode})"
    elif npp_status == "MATCH" and not ok_fid:
        row["Status_Final"] = "SERTIFIKAT TIDAK SESUAI"
        row["Detail"] = f"PDF:{chosen_pdf.get('norm','-')} | Excel:{chosen_excel.get('norm','-')} | {mode}"
    elif npp_status == "MISMATCH" and not ok_fid:
        row["Status_Final"] = "NPP & SERTIFIKAT TIDAK SESUAI"
        row["Detail"] = f"NPP PDF={npp_pdf} != {target_npp} | fidusia {mode}"
    else:
        row["Status_Final"] = "CEK MANUAL"
        row["Detail"] = f"NPP:{npp_status} | fidusia:{'OK' if ok_fid else 'NO'} | {mode}"

    return row

# ===================== EXPORT EXCEL =====================
def safe_sheet_name(name: str, used: set) -> str:
    name = (name or "UNKNOWN").strip()
    name = re.sub(r"[:\\/?*\[\]]", "_", name)
    name = name[:31] if len(name) > 31 else name
    base = name
    i = 1
    while name in used:
        suffix = f"_{i}"
        name = (base[:31-len(suffix)] + suffix) if len(base) + len(suffix) > 31 else (base + suffix)
        i += 1
    used.add(name)
    return name

def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    used = set()

    summary = (
        df.pivot_table(
            index=["Tanggal ISO", "Tanggal Folder"],
            columns="Status_Final",
            aggfunc="size",
            fill_value=0
        ).reset_index()
    )

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="ALL", index=False)
        summary.to_excel(writer, sheet_name="SUMMARY_TGL", index=False)

        for (iso, disp), g in df.groupby(["Tanggal ISO", "Tanggal Folder"], dropna=False):
            key = disp if disp else (iso if iso else "UNKNOWN")
            sh = safe_sheet_name(key, used)
            g.to_excel(writer, sheet_name=sh, index=False)

    output.seek(0)
    return output.getvalue()

# ===================== UI =====================
st.set_page_config(page_title="Digital FullCheck v2 (NPP mismatch aware)", layout="wide")
st.title("✅ DIGITAL FullCheck v2 (NPP Mismatch Aware) - 1x RUN Rekursif")
st.caption("Digital-only (cepat). Jika NPP di PDF beda dengan nama file, status jadi 'NPP TIDAK SESUAI' (bukan CEK MANUAL).")

uploaded_excel = st.sidebar.file_uploader(
    "Upload Excel (Kolom 1=NPP, Kolom 2=No Fidusia/Sertifikat)",
    type=["xlsx", "xls"]
)

excel_dict = {}
sheet_name = ""
preview_df = pd.DataFrame()

if uploaded_excel:
    try:
        excel_dict, sheet_name, preview_df = load_excel_dict(uploaded_excel)
        if excel_dict:
            st.sidebar.success(f"Sheet dipilih: {sheet_name}")
            st.sidebar.success(f"DB Loaded: {len(excel_dict):,} record")
            with st.sidebar.expander("Preview (10 baris)"):
                st.dataframe(preview_df.head(10), use_container_width=True)
        else:
            st.sidebar.error("Tidak menemukan sheet data yang valid.")
    except Exception as e:
        st.sidebar.error(f"Gagal baca Excel: {e}")

root_folder = st.text_input("Path Folder Induk (scan semua subfolder):", r"D:\Ardi\Megabank\FIDUSIA")

max_workers = st.sidebar.slider("Parallel Workers (Thread)", 1, 24, 12)
max_inflight = st.sidebar.slider("Max Inflight Tasks (stabil RAM)", 50, 1500, 400, step=50)

pages_first = st.sidebar.selectbox("Baca awal halaman (cepat)", [1, 2], index=1)
pages_max = st.sidebar.slider("Maks halaman jika belum yakin", 1, 12, 6)

if st.button("Mulai Cek (DIGITAL FAST v2)"):
    if not excel_dict:
        st.error("Upload Excel dulu.")
        st.stop()
    if not os.path.exists(root_folder):
        st.error("Path folder tidak ditemukan.")
        st.stop()

    with st.spinner("🔎 Scanning semua PDF (rekursif)..."):
        pdf_paths = collect_pdf_paths(root_folder)

    if not pdf_paths:
        st.warning("Tidak ada PDF ditemukan.")
        st.stop()

    st.info(f"📂 Ditemukan **{len(pdf_paths):,}** PDF. Mulai proses...")

    results = []
    bar = st.progress(0)
    txt = st.empty()

    total = len(pdf_paths)
    done = 0

    it = iter(pdf_paths)
    inflight = set()

    with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
        for _ in range(min(max_inflight, total)):
            try:
                p = next(it)
            except StopIteration:
                break
            inflight.add(executor.submit(process_one_pdf, (p, excel_dict, pages_first, pages_max)))

        while inflight:
            done_futs, inflight = concurrent.futures.wait(inflight, return_when=FIRST_COMPLETED)
            for fut in done_futs:
                res = fut.result()
                results.append(res)
                done += 1

                if done % 10 == 0 or done == total:
                    bar.progress(done / total)
                    txt.text(f"{done:,}/{total:,}")

                try:
                    p = next(it)
                    inflight.add(executor.submit(process_one_pdf, (p, excel_dict, pages_first, pages_max)))
                except StopIteration:
                    pass

    st.success("✅ Selesai")
    df = pd.DataFrame(results)

    def color_status(v):
        s = str(v)
        if s == "SESUAI":
            return "color: #25d366; font-weight: bold"
        if "TIDAK SESUAI" in s:
            return "color: #ff4d4d; font-weight: bold"
        if "CEK MANUAL" in s:
            return "color: #f1c40f; font-weight: bold"
        if "UNREADABLE" in s:    
            return "color: #999; font-weight: bold"
        return ""

    st.dataframe(df.style.applymap(color_status, subset=["Status_Final"]), use_container_width=True, height=650)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("SESUAI", int((df["Status_Final"] == "SESUAI").sum()))
    c2.metric("SERT SALAH", int((df["Status_Final"] == "SERTIFIKAT TIDAK SESUAI").sum()))
    c3.metric("NPP SALAH", int((df["Status_Final"] == "NPP TIDAK SESUAI").sum()))
    c4.metric("UNREADABLE", int((df["Status_Final"] == "UNREADABLE_SCAN_OR_IMAGE").sum()))

    excel_bytes = to_excel_bytes(df)
    st.download_button(
        "📥 Download Excel (group per tanggal folder)",
        data=excel_bytes,
        file_name=f"hasil_digital_fullcheck_v2_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
