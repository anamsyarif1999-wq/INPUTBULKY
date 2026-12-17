import asyncio
import io
import json
import os
import random
import re
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

import pandas as pd
import streamlit as st
from playwright.sync_api import sync_playwright

# =====================================================
# CONFIG
# =====================================================

DEFAULT_FORM_URL = (
    "https://docs.google.com/forms/d/e/"
    "1FAIpQLSf6sxbgrC1VXCGatOJHwc6GQryKjuA4hnm_bNYs6stqFroBQw/viewform"
)
BASE_DIR = Path(__file__).resolve().parent
PROGRESS_FILE = BASE_DIR / "progress_bulky.json"
PROFILE_DIR = BASE_DIR / "chrome_profile_bulky"
CDP_URL = "http://127.0.0.1:9222"

COL_RESI = "SPX Tracking Number"
FIELDS = {
    COL_RESI: "Bulky - SPX Tracking Number",
    "Panjang": "Bulky - Panjang",
    "Lebar": "Bulky - Lebar",
    "Tinggi": "Bulky - Tinggi",
}
DIMS = ["Panjang", "Lebar", "Tinggi"]


class BelumTerkirim(Exception):
    """Gagal sebelum tombol Submit diklik. Aman diulang."""


class PerluCek(Exception):
    """Submit sudah diklik tapi hasilnya tidak pasti. Jangan diulang otomatis."""


# =====================================================
# PROGRESS (per nomor resi: "done" / "cek")
# =====================================================

def load_progress():
    if not PROGRESS_FILE.exists():
        return {}
    return json.loads(PROGRESS_FILE.read_text())


def save_status(resi, status):
    data = load_progress()
    data[resi] = status
    tmp = PROGRESS_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=2))
    os.replace(tmp, PROGRESS_FILE)


# =====================================================
# DATA
# =====================================================

def clean(value):
    if pd.isna(value):
        return ""
    value = str(value).strip()
    return value[:-2] if value.endswith(".0") else value


def prepare(df):
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in FIELDS if c not in df.columns]
    if missing:
        return None, [f"Kolom tidak ditemukan: {missing}"]

    df = df[list(FIELDS)].dropna(how="all").copy()
    for c in FIELDS:
        df[c] = df[c].map(clean)
    df[COL_RESI] = df[COL_RESI].str.upper()

    errors = []
    for idx, row in df.iterrows():
        line = idx + 2
        if not re.fullmatch(r"SPXID[0-9A-Z]+", row[COL_RESI]):
            errors.append(f"Baris {line}: nomor resi tidak valid '{row[COL_RESI]}'")
        for c in DIMS:
            if not re.fullmatch(r"\d+([.,]\d+)?", row[c]) or float(row[c].replace(",", ".")) <= 0:
                errors.append(f"Baris {line}: {c} tidak valid '{row[c]}'")

    dup = df[COL_RESI][df[COL_RESI].duplicated()].unique()
    if len(dup):
        errors.append(f"Resi dobel di Excel: {', '.join(dup)}")
    return df, errors


# =====================================================
# CHROME
# =====================================================

def find_chrome():
    candidates = [
        Path(os.environ.get(k, "")) / "Google/Chrome/Application/chrome.exe"
        for k in ["PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"]
    ]
    return next((str(p) for p in candidates if p.is_file()), None)


def chrome_ready():
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        opener.open(CDP_URL + "/json/version", timeout=2)
        return True
    except OSError:
        return False


def open_chrome(url):
    exe = find_chrome()
    if not exe:
        return False
    subprocess.Popen([
        exe,
        "--remote-debugging-port=9222",
        f"--user-data-dir={PROFILE_DIR}",
        "--no-first-run",
        url,
    ])
    return True


# =====================================================
# ISI FORM
# =====================================================

def button(page, pattern):
    return page.get_by_role("button", name=re.compile(rf"^\s*({pattern})\s*$", re.I))


def field(page, title):
    return (
        page.locator('div[role="listitem"]')
        .filter(has_text=title)
        .locator('input[type="text"]')
    )


def fill_form(page, url, row, do_submit=True):
    try:
        page.goto(url, wait_until="load", timeout=60000)
        if "accounts.google.com" in page.url:
            raise BelumTerkirim("Belum login. Login dulu di jendela Chrome.")

        resi_box = field(page, FIELDS[COL_RESI])
        nxt = button(page, "Next|Berikutnya")
        resi_box.or_(nxt).first.wait_for(timeout=30000)

        # Halaman 1 (dilewati kalau draft langsung membuka halaman 2)
        if not resi_box.is_visible():
            box = page.get_by_role("checkbox")
            if box.count() and box.first.get_attribute("aria-checked") != "true":
                box.first.click()
            radio = page.get_by_role("radio", name="Bulky", exact=True)
            if radio.get_attribute("aria-checked") != "true":
                radio.click()
            nxt.click()
            resi_box.wait_for(timeout=30000)

        for col, title in FIELDS.items():
            f = field(page, title)
            f.fill(row[col], timeout=15000)
            if f.input_value() != row[col]:
                raise BelumTerkirim(f"Isian {col} tidak sesuai")

        submit = button(page, "Submit|Kirim")
        submit.wait_for(timeout=15000)
    except BelumTerkirim:
        raise
    except Exception as e:
        raise BelumTerkirim(str(e)) from e

    if not do_submit:
        return

    try:
        submit.click()
        page.get_by_text(
            re.compile("response has been recorded|(jawaban|tanggapan) Anda telah direkam", re.I)
        ).wait_for(timeout=45000)
    except Exception as e:
        raise PerluCek(str(e)) from e


# =====================================================
# UI
# =====================================================

def main():
    st.set_page_config(page_title="Bulky Importer", layout="wide")
    st.title("Excel → Google Form Bulky (Jakenan)")

    url = st.text_input("Link form", DEFAULT_FORM_URL)

    st.subheader("1. Buka Chrome & login")
    if st.button("Buka Chrome"):
        if chrome_ready():
            st.info("Chrome sudah terbuka.")
        elif open_chrome(url):
            st.success("Chrome terbuka. Login akun kantor sampai form kelihatan (cukup sekali).")
        else:
            st.error("chrome.exe tidak ditemukan.")

    st.subheader("2. Upload Excel")
    buf = io.BytesIO()
    pd.DataFrame(
        [["SPXID06634563444C", 200, 20, 20]], columns=list(FIELDS)
    ).to_excel(buf, index=False)
    st.download_button("Download template Excel", buf.getvalue(), "template_bulky.xlsx")

    file = st.file_uploader("Upload Excel", type=["xlsx"])
    if not file:
        return

    df, errors = prepare(pd.read_excel(file, engine="openpyxl", dtype=str))
    for e in errors:
        st.error(e)
    if errors:
        return

    progress = load_progress()
    view = df.assign(Status=df[COL_RESI].map(lambda r: progress.get(r, "belum")))
    st.dataframe(view, use_container_width=True)

    cek = view[view.Status == "cek"][COL_RESI].tolist()
    if cek:
        st.warning("Cek dulu di spreadsheet, resi ini mungkin sudah masuk: " + ", ".join(cek))
        pilih = st.selectbox("Resi", cek)
        a, b = st.columns(2)
        if a.button("Sudah ada di spreadsheet"):
            save_status(pilih, "done")
            st.rerun()
        if b.button("Belum ada, kirim ulang nanti"):
            save_status(pilih, "belum")
            st.rerun()

    todo = view[~view.Status.isin(["done", "cek"])]
    st.write(f"Total: {len(df)} | Akan dikirim: {len(todo)}")

    st.subheader("3. Jalankan")
    c1, c2 = st.columns(2)
    min_delay = c1.number_input("Jeda minimum (detik)", 0, 120, 3)
    max_delay = c2.number_input("Jeda maksimum (detik)", 0, 300, 6)

    b1, b2 = st.columns(2)
    test = b1.button("TES (isi 1 data, tidak di-submit)", disabled=todo.empty)
    start = b2.button("START IMPORT", type="primary", disabled=todo.empty)
    if not (test or start):
        return

    if not chrome_ready():
        st.error("Chrome belum terbuka. Klik 'Buka Chrome' dulu.")
        return

    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    bar = st.progress(0.0)
    status = st.empty()
    rows = todo.head(1) if test else todo

    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(CDP_URL)
        page = browser.contexts[0].new_page()

        for n, (_, row) in enumerate(rows.iterrows(), 1):
            resi = row[COL_RESI]
            status.info(f"[{n}/{len(rows)}] {resi} ...")
            try:
                fill_form(page, url, row, do_submit=not test)
            except BelumTerkirim as e:
                status.error(f"{resi} belum terkirim, proses dihentikan.\n\n{e}")
                return
            except PerluCek as e:
                save_status(resi, "cek")
                status.error(
                    f"{resi}: Submit sudah diklik tapi konfirmasi tidak muncul. "
                    f"Cek spreadsheet dulu. Proses dihentikan.\n\n{e}"
                )
                return

            if test:
                status.success("Form sudah terisi. Periksa di Chrome (tab baru), jangan lupa tidak di-submit.")
                return

            save_status(resi, "done")
            bar.progress(n / len(rows))
            if n < len(rows):
                time.sleep(random.uniform(min_delay, max(min_delay, max_delay)))

        page.close()
    status.success(f"Selesai. {len(rows)} data terkirim.")


if __name__ == "__main__":
    main()
