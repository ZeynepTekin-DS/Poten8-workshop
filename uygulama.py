import base64
import calendar
from datetime import date
from pathlib import Path
import sqlite3
import openpyxl
import pandas as pd
import requests
import streamlit as st

st.set_page_config(
    page_title="Potansiyel Yapılandırma Enstitüsü | Planlama",
    layout="wide",
)

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "poten8_canli.db"
EXCEL_PATH = BASE_DIR / "poten8_canli_kayit.xlsx"

GITHUB_OWNER = "ZeynepTekin-DS"
GITHUB_REPO = "Poten8-workshop"
GITHUB_BRANCH = "main"
GITHUB_EXCEL_PATH = "poten8_canli_kayit.xlsx"

GUNLER = {
    0: "Pazartesi",
    1: "Salı",
    2: "Çarşamba",
    3: "Perşembe",
    4: "Cuma",
    5: "Cumartesi",
    6: "Pazar",
}
AYLAR = {
    1: "Ocak",
    2: "Şubat",
    3: "Mart",
    4: "Nisan",
    5: "Mayıs",
    6: "Haziran",
    7: "Temmuz",
    8: "Ağustos",
    9: "Eylül",
    10: "Ekim",
    11: "Kasım",
    12: "Aralık",
}
NOT_RENKLERI = [
    ("#E0F2FE", "#0284C7", "#FBCFE8"),
    ("#DCFCE7", "#16A34A", "#E9D5FF"),
    ("#FCE7F3", "#DB2777", "#BBF7D0"),
    ("#F3E8FF", "#7E22CE", "#BAE6FD"),
]
GRAFIK_RENKLERI = [
    "#0284C7",
    "#16A34A",
    "#DB2777",
    "#7E22CE",
    "#0D9488",
    "#EA580C",
    "#2563EB",
    "#9333EA",
]


def deniz_resmi_b64():
    adaylar = [
        BASE_DIR / "deniz.jpg",
        BASE_DIR / "deniz.jpeg",
        BASE_DIR / "deniz.png",
        BASE_DIR / "deniz.webp",
    ]
    for p in adaylar:
        if p.exists():
            return base64.b64encode(p.read_bytes()).decode("utf-8")
    return None


def varsayilan_deniz_svg_b64():
    svg = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1440 800"><defs><linearGradient id="seaGrad" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#0369A1"/><stop offset="50%" stop-color="#0284C7"/><stop offset="100%" stop-color="#0F766E"/></linearGradient></defs><rect width="1440" height="800" fill="url(#seaGrad)"/><path d="M0,220 C310,130 610,300 940,195 C1160,125 1320,185 1440,160 L1440,800 L0,800 Z" fill="#38BDF8" fill-opacity="0.40"/><path d="M0,340 C340,260 650,420 1010,310 C1220,245 1340,300 1440,280 L1440,800 L0,800 Z" fill="#86EFAC" fill-opacity="0.24"/><path d="M0,470 C380,395 720,540 1090,440 C1260,395 1360,435 1440,420 L1440,800 L0,800 Z" fill="#FBCFE8" fill-opacity="0.18"/></svg>"""
    return base64.b64encode(svg.encode("utf-8")).decode("utf-8")


def atolye_ikon_svg(ad):
    k = (ad or "").lower()
    if "dikiş" in k or "dikis" in k or "kulp" in k:
        return """<svg width="34" height="34" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg"><rect x="2" y="2" width="32" height="32" rx="10" fill="#FCE7F3" stroke="#DB2777" stroke-width="2"/><path d="M10 25L25 10" stroke="#831843" stroke-width="2.5" stroke-linecap="round"/><circle cx="25.5" cy="9.5" r="2.5" stroke="#DB2777" stroke-width="2"/><path d="M11 24C8 27 12 31 16 28C19 26 21 23 24 25" stroke="#EC4899" stroke-width="2" stroke-linecap="round"/></svg>"""
    if "ebru" in k or "boya" in k or "fırça" in k or "firca" in k:
        return """<svg width="34" height="34" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg"><rect x="2" y="2" width="32" height="32" rx="10" fill="#E0F2FE" stroke="#0284C7" stroke-width="2"/><circle cx="15" cy="18" r="6" stroke="#0284C7" stroke-width="2.2"/><circle cx="21" cy="15" r="4" stroke="#16A34A" stroke-width="2"/><path d="M10 27L16 21" stroke="#0369A1" stroke-width="2.6" stroke-linecap="round"/></svg>"""
    if "robot" in k or "kod" in k:
        return """<svg width="34" height="34" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg"><rect x="2" y="2" width="32" height="32" rx="10" fill="#F3E8FF" stroke="#7E22CE" stroke-width="2"/><rect x="10" y="12" width="16" height="12" rx="3" stroke="#581C87" stroke-width="2.2"/><circle cx="15" cy="18" r="2" fill="#7E22CE"/><circle cx="21" cy="18" r="2" fill="#16A34A"/><path d="M18 8V12" stroke="#7E22CE" stroke-width="2.2" stroke-linecap="round"/></svg>"""
    return """<svg width="34" height="34" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg"><rect x="2" y="2" width="32" height="32" rx="10" fill="#DCFCE7" stroke="#16A34A" stroke-width="2"/><path d="M8 19C11 15 15 15 18 19C21 23 25 23 28 19" stroke="#15803D" stroke-width="2.4" stroke-linecap="round"/><path d="M9 24C12 21 15 21 18 24C21 27 24 27 27 24" stroke="#0284C7" stroke-width="2" stroke-linecap="round"/></svg>"""


b64_img = deniz_resmi_b64()
if b64_img:
    bg_css = f""".stApp {{ background-image: linear-gradient(180deg, rgba(224, 242, 254, 0.50) 0%, rgba(220, 252, 231, 0.65) 45%, rgba(252, 231, 243, 0.72) 100%), url("data:image/jpeg;base64,{b64_img}"); background-size: cover; background-position: center; background-attachment: fixed; color: #0F172A; }}"""
    banner_css = f"""background-image: linear-gradient(120deg, rgba(3, 105, 161, 0.78) 0%, rgba(21, 128, 61, 0.72) 55%, rgba(110, 38, 110, 0.74) 100%), url("data:image/jpeg;base64,{b64_img}"); background-size: cover; background-position: center;"""
else:
    svg_b64 = varsayilan_deniz_svg_b64()
    bg_css = f""".stApp {{ background-image: linear-gradient(180deg, rgba(224, 242, 254, 0.48) 0%, rgba(220, 252, 231, 0.65) 45%, rgba(252, 231, 243, 0.72) 100%), url("data:image/svg+xml;base64,{svg_b64}"); background-size: cover; background-position: center; background-attachment: fixed; color: #0F172A; }}"""
    banner_css = f"""background-image: linear-gradient(120deg, rgba(3, 105, 161, 0.78) 0%, rgba(21, 128, 61, 0.72) 55%, rgba(110, 38, 110, 0.74) 100%), url("data:image/svg+xml;base64,{svg_b64}"); background-size: cover; background-position: center;"""

st.markdown(
    f"""<style>
{bg_css}
.poten8-sag-ust {{
    position: fixed;
    top: 52px;
    right: 22px;
    z-index: 9999;
    background: linear-gradient(135deg, #0369A1 0%, #15803D 55%, #7E22CE 100%);
    color: #FFFFFF;
    border: 2px solid rgba(255, 255, 255, 0.85);
    border-radius: 14px;
    padding: 7px 15px;
    font-size: 16px;
    font-weight: 900;
    letter-spacing: 1.5px;
    box-shadow: 0 8px 20px rgba(15, 23, 42, 0.22);
}}
.ust-kutu {{
    {banner_css}
    border: 2px solid #86EFAC;
    outline: 3px solid rgba(251, 207, 232, 0.45);
    border-radius: 22px;
    padding: 24px 28px;
    color: #FFFFFF;
    margin-bottom: 16px;
    box-shadow: 0 12px 28px rgba(3, 105, 161, 0.22);
}}
.ust-kutu h1 {{ margin: 0; font-size: 33px; font-weight: 900; color: #FFFFFF; }}
.ust-kutu p {{ margin: 6px 0 0 0; font-size: 18px; font-weight: 700; color: #DCFCE7; }}
.kart {{
    background: rgba(255, 255, 255, 0.95);
    border: 2px solid #7DD3FC;
    outline: 3px solid rgba(134, 239, 172, 0.35);
    border-left: 7px solid #0284C7;
    border-radius: 16px;
    padding: 15px 18px;
    margin-bottom: 12px;
    box-shadow: 0 8px 20px rgba(2, 132, 199, 0.10);
}}
.kart-pembe {{
    border-left-color: #DB2777 !important;
    border-color: #F9A8D4 !important;
}}
.kart-yesil {{
    border-left-color: #16A34A !important;
    border-color: #86EFAC !important;
}}
.kart-murdm {{
    border-left-color: #7E22CE !important;
    border-color: #D8B4FE !important;
}}
.doluluk-panel {{
    background: rgba(255, 255, 255, 0.96);
    border: 2px solid #BAE6FD;
    border-radius: 16px;
    padding: 18px 20px 14px 20px;
    box-shadow: 0 8px 20px rgba(2, 132, 199, 0.10);
    margin-bottom: 12px;
}}
.doluluk-izgara {{
    display: flex;
    align-items: flex-end;
    justify-content: space-around;
    gap: 14px;
    min-height: 220px;
    padding: 16px 8px 10px 8px;
    border-bottom: 2px solid #CBD5E1;
    overflow-x: auto;
}}
.doluluk-sutun-wrap {{
    display: flex;
    flex-direction: column;
    align-items: center;
    min-width: 72px;
    flex: 1;
}}
.doluluk-deger {{
    font-size: 12.5px;
    font-weight: 800;
    color: #0F172A;
    margin-bottom: 6px;
    white-space: nowrap;
}}
.doluluk-sutun {{
    width: 46px;
    border-radius: 10px 10px 0 0;
    transition: transform 0.15s ease, opacity 0.15s ease;
    box-shadow: 0 4px 10px rgba(15, 23, 42, 0.14);
}}
.doluluk-sutun:hover {{
    transform: translateY(-3px);
    opacity: 0.92;
}}
.doluluk-etiket {{
    margin-top: 10px;
    font-size: 12.5px;
    font-weight: 800;
    color: #1E293B;
    text-align: center;
    line-height: 1.25;
}}
.gun-kutu {{
    background: rgba(255, 255, 255, 0.95);
    border: 2px solid #BAE6FD;
    border-radius: 14px;
    padding: 8px;
    min-height: 125px;
    margin-bottom: 8px;
}}
.gun-bugun {{
    background: #F0FDF4;
    border: 2.5px solid #16A34A;
    outline: 3px solid rgba(134, 239, 172, 0.45);
    border-radius: 14px;
    padding: 8px;
    min-height: 125px;
    margin-bottom: 8px;
}}
.etkinlik-etiket {{
    background: #E0F2FE;
    border-left: 3px solid #0284C7;
    border-radius: 6px;
    padding: 3px 6px;
    margin-top: 4px;
    font-size: 11.5px;
    font-weight: 700;
    color: #0C4A6E;
}}
.igne-not {{
    border-radius: 14px;
    padding: 16px;
    margin-bottom: 10px;
    border-width: 2px;
    border-style: solid;
    box-shadow: 0 8px 18px rgba(15, 23, 42, 0.10);
}}
.alt-not {{
    text-align: center;
    font-size: 12px;
    color: #334155;
    margin-top: 24px;
    padding-top: 10px;
    border-top: 1px solid #CBD5E1;
}}
.stTabs [data-baseweb="tab"] {{
    background-color: rgba(255, 255, 255, 0.90);
    border: 1.5px solid #7DD3FC;
    border-radius: 12px;
    padding: 8px 16px;
    font-weight: 800;
    color: #0C4A6E;
}}
.stTabs [aria-selected="true"] {{
    background: linear-gradient(135deg, #0284C7 0%, #16A34A 65%, #7E22CE 100%) !important;
    color: #FFFFFF !important;
}}
</style>
<div class="poten8-sag-ust">POTEN -8</div>""",
    unsafe_allow_html=True,
)


def _github_token():
    try:
        return st.secrets.get("GITHUB_TOKEN", "")
    except Exception:
        return ""


def _github_headers():
    token = _github_token()
    if not token:
        return None
    return {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
    }


def _github_api_url():
    return f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/contents/{GITHUB_EXCEL_PATH}"


def github_excel_indir():
    headers = _github_headers()
    if not headers:
        return False
    try:
        resp = requests.get(
            _github_api_url(),
            headers=headers,
            params={"ref": GITHUB_BRANCH},
            timeout=20,
        )
        if resp.status_code == 200:
            payload = resp.json()
            st.session_state["github_excel_sha"] = payload.get("sha")
            icerik_b64 = (payload.get("content") or "").replace("\n", "")
            if icerik_b64:
                EXCEL_PATH.write_bytes(base64.b64decode(icerik_b64))
                return True
        elif resp.status_code == 404:
            st.session_state["github_excel_sha"] = None
    except Exception:
        pass
    return False


def github_excel_yukle(mesaj="Update poten8_canli_kayit.xlsx"):
    headers = _github_headers()
    if not headers or not EXCEL_PATH.exists():
        return False
    try:
        url = _github_api_url()
        sha = st.session_state.get("github_excel_sha")
        if not sha:
            get_resp = requests.get(
                url,
                headers=headers,
                params={"ref": GITHUB_BRANCH},
                timeout=20,
            )
            if get_resp.status_code == 200:
                sha = get_resp.json().get("sha")

        b64_icerik = base64.b64encode(EXCEL_PATH.read_bytes()).decode("utf-8")
        govde = {
            "message": mesaj,
            "content": b64_icerik,
            "branch": GITHUB_BRANCH,
        }
        if sha:
            govde["sha"] = sha

        put_resp = requests.put(url, headers=headers, json=govde, timeout=20)
        if put_resp.status_code == 409:
            get_resp = requests.get(
                url,
                headers=headers,
                params={"ref": GITHUB_BRANCH},
                timeout=20,
            )
            if get_resp.status_code == 200:
                govde["sha"] = get_resp.json().get("sha")
                put_resp = requests.put(url, headers=headers, json=govde, timeout=20)

        put_resp.raise_for_status()
        yeni_sha = put_resp.json().get("content", {}).get("sha")
        if yeni_sha:
            st.session_state["github_excel_sha"] = yeni_sha
        return True
    except Exception:
        return False


def conn_al():
    c = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    c.row_factory = sqlite3.Row
    return c


def excel_kaydet():
    c = conn_al()
    wb = openpyxl.Workbook()
    ilk = wb.active
    sorgular = {
        "Atolyeler": "SELECT ad, sure_dk, kontenjan, ucret, not_metni FROM atolyeler ORDER BY ad",
        "Kayitlar": "SELECT id, tarih, gun, bas_saat, bit_saat, atolye_adi, kisi_adi, odendi FROM kayitlar ORDER BY tarih, bas_saat",
        "Malzemeler": "SELECT id, atolye_adi, malzeme_adi, alindi FROM malzemeler ORDER BY id",
        "Notlar": "SELECT id, yazar, baslik, icerik, tarih FROM notlar ORDER BY id DESC",
    }
    for sayfa, sql in sorgular.items():
        ws = wb.create_sheet(title=sayfa)
        rows = c.execute(sql).fetchall()
        if rows:
            cols = list(rows[0].keys())
            ws.append(cols)
            for r in rows:
                ws.append([r[k] for k in cols])
        else:
            ws.append(["Bos"])
    wb.remove(ilk)
    wb.save(EXCEL_PATH)
    c.close()
    github_excel_yukle()


def excel_yukle(c=None):
    if not EXCEL_PATH.exists():
        return
    wb = openpyxl.load_workbook(EXCEL_PATH)
    kendi_baglantisi = c is None
    if kendi_baglantisi:
        c = conn_al()
    cur = c.cursor()

    if "Atolyeler" in wb.sheetnames:
        satirlar = list(wb["Atolyeler"].iter_rows(values_only=True))
        if len(satirlar) > 1 and satirlar[1][0] != "Bos":
            cur.execute("DELETE FROM atolyeler")
            for r in satirlar[1:]:
                if r[0]:
                    cur.execute(
                        "INSERT OR REPLACE INTO atolyeler (ad, sure_dk, kontenjan, ucret, not_metni, aktif) VALUES (?, ?, ?, ?, ?, 1)",
                        (str(r[0]), int(r[1] or 90), int(r[2] or 20), float(r[3] or 0), str(r[4] or "")),
                    )

    if "Kayitlar" in wb.sheetnames:
        satirlar = list(wb["Kayitlar"].iter_rows(values_only=True))
        if len(satirlar) > 1 and satirlar[1][0] != "Bos":
            cur.execute("DELETE FROM kayitlar")
            for r in satirlar[1:]:
                if r[1] and r[5]:
                    cur.execute(
                        "INSERT INTO kayitlar (tarih, gun, bas_saat, bit_saat, atolye_adi, kisi_adi, odendi) VALUES (?, ?, ?, ?, ?, ?, ?)",
                        (str(r[1]), str(r[2] or ""), str(r[3] or "09:00"), str(r[4] or "10:00"), str(r[5]), str(r[6] or ""), int(r[7] or 0)),
                    )

    if "Malzemeler" in wb.sheetnames:
        satirlar = list(wb["Malzemeler"].iter_rows(values_only=True))
        if len(satirlar) > 1 and satirlar[1][0] != "Bos":
            cur.execute("DELETE FROM malzemeler")
            for r in satirlar[1:]:
                if r[2]:
                    cur.execute(
                        "INSERT INTO malzemeler (atolye_adi, malzeme_adi, alindi) VALUES (?, ?, ?)",
                        (str(r[1] or "Genel"), str(r[2]), int(r[3] or 0)),
                    )

    if "Notlar" in wb.sheetnames:
        satirlar = list(wb["Notlar"].iter_rows(values_only=True))
        cur.execute("DELETE FROM notlar")
        if len(satirlar) > 1 and satirlar[1][0] != "Bos":
            for r in satirlar[1:]:
                if r[3]:
                    cur.execute(
                        "INSERT INTO notlar (yazar, baslik, icerik, tarih) VALUES (?, ?, ?, ?)",
                        (str(r[1] or "Ekip"), str(r[2] or "Not"), str(r[3]), str(r[4] or str(date.today()))),
                    )

    c.commit()
    if kendi_baglantisi:
        c.close()


def odendi_degistir(kayit_id, state_key):
    yeni_deger = int(bool(st.session_state.get(state_key, False)))
    c = conn_al()
    c.execute("UPDATE kayitlar SET odendi=? WHERE id=?", (yeni_deger, kayit_id))
    c.commit()
    c.close()
    excel_kaydet()


def malzeme_degistir(malzeme_id, state_key):
    yeni_deger = int(bool(st.session_state.get(state_key, False)))
    c = conn_al()
    c.execute("UPDATE malzemeler SET alindi=? WHERE id=?", (yeni_deger, malzeme_id))
    c.commit()
    c.close()
    excel_kaydet()


def kur():
    c = conn_al()
    cur = c.cursor()
    cur.execute(
        """CREATE TABLE IF NOT EXISTS atolyeler (
            ad TEXT PRIMARY KEY,
            sure_dk INTEGER,
            kontenjan INTEGER DEFAULT 20,
            ucret REAL,
            not_metni TEXT,
            aktif INTEGER DEFAULT 1
        )"""
    )
    kolonlar = [row[1] for row in cur.execute("PRAGMA table_info(atolyeler)").fetchall()]
    if "aktif" not in kolonlar:
        cur.execute("ALTER TABLE atolyeler ADD COLUMN aktif INTEGER DEFAULT 1")

    cur.execute(
        "CREATE TABLE IF NOT EXISTS kayitlar (id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT, gun TEXT, bas_saat TEXT, bit_saat TEXT, atolye_adi TEXT, kisi_adi TEXT, odendi INTEGER DEFAULT 0)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS malzemeler (id INTEGER PRIMARY KEY AUTOINCREMENT, atolye_adi TEXT, malzeme_adi TEXT, alindi INTEGER DEFAULT 0)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS notlar (id INTEGER PRIMARY KEY AUTOINCREMENT, yazar TEXT, baslik TEXT, icerik TEXT, tarih TEXT)"
    )

    if cur.execute("SELECT COUNT(*) FROM atolyeler").fetchone()[0] == 0:
        cur.executemany(
            "INSERT INTO atolyeler (ad, sure_dk, kontenjan, ucret, not_metni, aktif) VALUES (?, ?, ?, ?, ?, 1)",
            [
                ("Robotik Kodlama", 90, 20, 850.0, "Setler hazır olmalı."),
                ("Ebru Atölyesi", 90, 20, 750.0, "Kitre ve boyalar kontrol edilecek."),
                ("Dikiş & Kulp", 90, 20, 800.0, "İğne ve kumaşlar ayrılacak."),
                ("Farkındalık", 60, 20, 650.0, "Sessiz ortam hazırlanacak."),
            ],
        )

    if cur.execute("SELECT COUNT(*) FROM malzemeler").fetchone()[0] == 0:
        cur.executemany(
            "INSERT INTO malzemeler (atolye_adi, malzeme_adi, alindi) VALUES (?, ?, ?)",
            [
                ("Ebru Atölyesi", "Kitre", 0),
                ("Ebru Atölyesi", "Kalem", 0),
                ("Robotik Kodlama", "Sensör seti", 0),
                ("Dikiş & Kulp", "İğne ve kumaş", 0),
            ],
        )

    c.commit()
    c.close()

    ilk_yukleme = not st.session_state.get("ilk_senkron_tamam", False)
    if ilk_yukleme:
        github_excel_indir()
        st.session_state["ilk_senkron_tamam"] = True
        if EXCEL_PATH.exists():
            excel_yukle()
        else:
            excel_kaydet()
    elif not EXCEL_PATH.exists():
        excel_kaydet()


kur()
bugun = date.today()
bugun_str = str(bugun)

c = conn_al()
atolyeler = c.execute("SELECT * FROM atolyeler ORDER BY ad").fetchall()
atolye_adlari = [a["ad"] for a in atolyeler]
ucret_haritasi = {a["ad"]: a["ucret"] for a in atolyeler}

st.markdown(
    f"""<div class="ust-kutu"><h1>🌿 Potansiyel Yapılandırma Enstitüsü</h1><p>Planlama</p><div style="margin-top:10px; font-size:13px;">{bugun_str} ({GUNLER[bugun.weekday()]})</div></div>""",
    unsafe_allow_html=True,
)

ust_sol, ust_sag = st.columns([6, 2])
with ust_sag:
    if st.button("Excel'e Kaydet", use_container_width=True, key="btn_excel_ust"):
        excel_kaydet()
        st.success(f"{EXCEL_PATH.name} güncellendi.")

t1, t2, t3, t4, t5 = st.tabs(["Atölyeler", "Kayıt & Doluluk", "Takvim", "Atölye Malzemeler", "Ekip Notları"])

with t1:
    sinif_listesi = ["", "kart-pembe", "kart-yesil", "kart-murdm"]
    for idx_a, a in enumerate(atolyeler):
        ek_sinif = sinif_listesi[idx_a % len(sinif_listesi)]
        kart_html = (
            f"""<div class="kart {ek_sinif}">"""
            f"""<div style="display:flex; align-items:center; gap:10px; font-size:20px; font-weight:800; color:#0C4A6E;">{atolye_ikon_svg(a['ad'])}<span>{a['ad']}</span></div>"""
            f"""<div style="font-size:14px; color:#334155; margin-top:8px;">Süre: <b>{a['sure_dk']} dk</b> • Kontenjan: <b>{a['kontenjan']}</b> • Ücret: <b>{a['ucret']} TL</b></div>"""
            f"""<div style="margin-top:8px; background:#F0F9FF; border:1px solid #BAE6FD; padding:8px 12px; border-radius:10px; color:#0F172A;"><b>Not:</b> {a['not_metni'] or '-'}</div>"""
            f"""</div>"""
        )
        st.markdown(kart_html, unsafe_allow_html=True)
        with st.expander(f"Düzenle / Sil — {a['ad']}"):
            with st.form(f"ed_at_{a['ad']}"):
                s1, s2, s3 = st.columns(3)
                ys = s1.number_input("Süre (dk)", min_value=15, max_value=360, value=int(a["sure_dk"]), step=15, key=f"ys_{a['ad']}")
                yk = s2.number_input("Kontenjan", min_value=1, max_value=100, value=int(a["kontenjan"]), key=f"yk_{a['ad']}")
                yu = s3.number_input("Ücret (TL)", min_value=0.0, max_value=100000.0, value=float(a["ucret"]), step=50.0, key=f"yu_{a['ad']}")
                yn = st.text_input("Küçük Not", value=a["not_metni"] or "", key=f"yn_{a['ad']}")
                if st.form_submit_button("Kaydet"):
                    c.execute("UPDATE atolyeler SET sure_dk=?, kontenjan=?, ucret=?, not_metni=? WHERE ad=?", (int(ys), int(yk), float(yu), yn.strip(), a["ad"]))
                    c.commit()
                    excel_kaydet()
                    st.rerun()
            if st.button("Atölyeyi Sil", key=f"del_at_{a['ad']}"):
                c.execute("DELETE FROM atolyeler WHERE ad=?", (a["ad"],))
                c.commit()
                excel_kaydet()
                st.rerun()

    st.divider()
    with st.form("yeni_at_form", clear_on_submit=True):
        st.subheader("Yeni Atölye Ekle")
        n1, n2, n3 = st.columns(3)
        ad = n1.text_input("Atölye Adı")
        sure = n2.number_input("Süre (dk)", min_value=15, max_value=360, value=90, step=15)
        kont = n3.number_input("Kontenjan", min_value=1, max_value=100, value=20)
        n4, n5 = st.columns([1, 2])
        ucret = n4.number_input("Ücret (TL)", min_value=0.0, max_value=100000.0, value=800.0, step=50.0)
        not_y = n5.text_input("Küçük Not")
        if st.form_submit_button("Atölye Ekle", use_container_width=True) and ad.strip():
            c.execute(
                "INSERT OR REPLACE INTO atolyeler (ad, sure_dk, kontenjan, ucret, not_metni, aktif) VALUES (?, ?, ?, ?, ?, 1)",
                (ad.strip(), int(sure), int(kont), float(ucret), not_y.strip()),
            )
            c.commit()
            excel_kaydet()
            st.rerun()

with t2:
    with st.form("kayit_form", clear_on_submit=True):
        st.subheader("Kayıt Oluştur")
        k1, k2 = st.columns(2)
        sec_at = k1.selectbox("Atölye", atolye_adlari or ["Atölye Yok"])
        sec_tar = k2.date_input("İleri Tarih", value=bugun, min_value=bugun)
        k3, k4, k5 = st.columns(3)
        sec_gun = k3.selectbox("Gün", list(GUNLER.values()), index=sec_tar.weekday())
        bas = k4.text_input("Başlangıç Saati", value="09:00")
        bit = k5.text_input("Bitiş Saati", value="10:00")
        k6, k7 = st.columns(2)
        kisi = k6.text_input("Katılımcı Adı")
        odendi = k7.checkbox("Ödeme Alındı")
        if st.form_submit_button("Kaydet", use_container_width=True) and kisi.strip():
            c.execute(
                "INSERT INTO kayitlar (tarih, gun, bas_saat, bit_saat, atolye_adi, kisi_adi, odendi) VALUES (?, ?, ?, ?, ?, ?, ?)",
                (str(sec_tar), sec_gun, bas.strip(), bit.strip(), sec_at, kisi.strip(), int(odendi)),
            )
            c.commit()
            excel_kaydet()
            st.rerun()

    st.divider()
    st.subheader("Dikey Doluluk Grafiği")
    kayitlar = c.execute("SELECT * FROM kayitlar ORDER BY id ASC").fetchall()

    if atolyeler:
        sayimlar = [sum(1 for x in kayitlar if x["atolye_adi"] == a["ad"]) for a in atolyeler]
        maks_say = max(sayimlar + [1])
        sutun_parcalari = []
        for idx_a, a in enumerate(atolyeler):
            say = sayimlar[idx_a]
            kap = max(1, int(a["kontenjan"] or 20))
            oran = round(min(100.0, say / kap * 100), 1)
            yukseklik_px = 10 if say == 0 else max(28, int((say / maks_say) * 155))
            renk = GRAFIK_RENKLERI[idx_a % len(GRAFIK_RENKLERI)]
            sutun_parcalari.append(
                f"""<div class="doluluk-sutun-wrap" title="Atölye: {a['ad']} | Kayıt Sayısı: {say} | Kontenjan: {kap} (%{oran})">"""
                f"""<div class="doluluk-deger">{say} kayıt (%{oran})</div>"""
                f"""<div class="doluluk-sutun" style="height:{yukseklik_px}px; background:{renk};"></div>"""
                f"""<div class="doluluk-etiket">{a['ad']}</div>"""
                f"""</div>"""
            )
        st.markdown(
            f"""<div class="doluluk-panel"><div class="doluluk-izgara">{''.join(sutun_parcalari)}</div></div>""",
            unsafe_allow_html=True,
        )

    st.divider()
    st.subheader("Kayıtlı Katılımcılar ve Ödeme Takibi")
    for r in kayitlar:
        ca, cb, cc = st.columns([5, 1.4, 1])
        ucret_tl = ucret_haritasi.get(r["atolye_adi"], 0)
        ca.markdown(
            f"""<div class='kart' style='padding:10px 14px; display:flex; align-items:center; gap:10px;'>{atolye_ikon_svg(r['atolye_adi'])}<div><b>{r['kisi_adi']}</b> — {r['atolye_adi']} ({ucret_tl} TL)<br><span style="font-size:13px; color:#475569;">{r['tarih']} ({r['gun']}) | {r['bas_saat']}-{r['bit_saat']}</span></div></div>""",
            unsafe_allow_html=True,
        )
        od_key = f"od_{r['id']}"
        cb.checkbox(
            "Ödendi",
            value=bool(r["odendi"]),
            key=od_key,
            on_change=odendi_degistir,
            args=(r["id"], od_key),
        )
        if cc.button("Sil", key=f"ksil_{r['id']}"):
            c.execute("DELETE FROM kayitlar WHERE id=?", (r["id"],))
            c.commit()
            excel_kaydet()
            st.rerun()

with t3:
    st.subheader("Takvim")
    tc1, tc2 = st.columns(2)
    yil = tc1.selectbox("Yıl", [2026, 2027], index=0 if bugun.year == 2026 else 1)
    ay = tc2.selectbox("Ay", list(AYLAR.keys()), index=bugun.month - 1, format_func=lambda x: f"{x:02d} - {AYLAR[x]}")

    kayitlar = c.execute("SELECT * FROM kayitlar ORDER BY bas_saat").fetchall()
    by_gun = {}
    for r in kayitlar:
        by_gun.setdefault(r["tarih"], []).append(r)

    h_cols = st.columns(7)
    for i, g in enumerate(["Pzt", "Sal", "Çar", "Per", "Cum", "Cmt", "Paz"]):
        h_cols[i].markdown(f"<div style='text-align:center;font-weight:800;'>{g}</div>", unsafe_allow_html=True)

    for hafta in calendar.Calendar(firstweekday=0).monthdayscalendar(yil, ay):
        g_cols = st.columns(7)
        for i, gun_no in enumerate(hafta):
            if gun_no == 0:
                g_cols[i].markdown("<div class='gun-kutu' style='opacity:0.35;'></div>", unsafe_allow_html=True)
            else:
                d_obj = date(yil, ay, gun_no)
                d_str = str(d_obj)
                sinif = "gun-bugun" if d_obj == bugun else "gun-kutu"
                satirlar_html = "".join(
                    f"<div class='etkinlik-etiket'>{x['atolye_adi']} — {x['kisi_adi']}<br>{x['bas_saat']}-{x['bit_saat']}</div>"
                    for x in by_gun.get(d_str, [])
                )
                g_cols[i].markdown(f"<div class='{sinif}'><b>{gun_no}</b>{satirlar_html}</div>", unsafe_allow_html=True)

with t4:
    st.subheader("Atölye Malzemeler")
    with st.form("malz_form", clear_on_submit=True):
        m1, m2 = st.columns([1, 2])
        m_at = m1.selectbox("Atölye", atolye_adlari or ["Genel"], key="m_at_sel")
        m_ad = m2.text_input("Malzeme Ekle", placeholder="Örn: Kitre, Kalem...")
        if st.form_submit_button("Malzeme Ekle", use_container_width=True) and m_ad.strip():
            c.execute("INSERT INTO malzemeler (atolye_adi, malzeme_adi, alindi) VALUES (?, ?, 0)", (m_at, m_ad.strip()))
            c.commit()
            excel_kaydet()
            st.rerun()

    hedef = atolye_adlari or ["Genel"]
    for i in range(0, len(hedef), 2):
        cols = st.columns(2)
        for j, at_adi in enumerate(hedef[i : i + 2]):
            with cols[j]:
                st.markdown(
                    f"<div class='kart' style='display:flex; align-items:center; gap:10px;'>{atolye_ikon_svg(at_adi)}<b>{at_adi}</b></div>",
                    unsafe_allow_html=True,
                )
                items = c.execute("SELECT * FROM malzemeler WHERE atolye_adi=? ORDER BY id", (at_adi,)).fetchall()
                for m in items:
                    ct, ca = st.columns([1, 6])
                    m_key = f"mtik_{m['id']}"
                    tik = ct.checkbox(
                        "Alındı",
                        value=bool(m["alindi"]),
                        key=m_key,
                        label_visibility="collapsed",
                        on_change=malzeme_degistir,
                        args=(m["id"], m_key),
                    )
                    cizgi = "text-decoration:line-through;color:#64748B;" if tik else "font-weight:700;color:#0F172A;"
                    ca.markdown(f"<div style='padding-top:4px;{cizgi}'>{m['malzeme_adi']}</div>", unsafe_allow_html=True)
                if st.button("Atölye Bitti / Malzemeleri Sil", key=f"bitir_{at_adi}", use_container_width=True):
                    c.execute("DELETE FROM malzemeler WHERE atolye_adi=?", (at_adi,))
                    c.commit()
                    excel_kaydet()
                    st.rerun()

with t5:
    st.subheader("Ekip Notları")
    with st.form("not_form", clear_on_submit=True):
        n1, n2 = st.columns(2)
        yazar = n1.text_input("Ekip Üyesi")
        baslik = n2.text_input("Başlık")
        icerik = st.text_area("Not")
        if st.form_submit_button("Notu İğnele", use_container_width=True) and icerik.strip():
            c.execute(
                "INSERT INTO notlar (yazar, baslik, icerik, tarih) VALUES (?, ?, ?, ?)",
                (yazar.strip() or "Ekip", baslik.strip() or "Not", icerik.strip(), bugun_str),
            )
            c.commit()
            excel_kaydet()
            st.rerun()

    notlar = c.execute("SELECT * FROM notlar ORDER BY id DESC").fetchall()
    for idx, n in enumerate(notlar):
        bg, nokta, kenar = NOT_RENKLERI[idx % len(NOT_RENKLERI)]
        nc1, nc2 = st.columns([6, 1.2])
        nc1.markdown(
            f"""<div class="igne-not" style="background:{bg}; border-color:{kenar};"><div style="width:12px;height:12px;border-radius:50%;background:{nokta};margin:0 auto 6px auto;"></div><b>{n['baslik']}</b> <span style="font-size:12px;">({n['yazar']} • {n['tarih']})</span><br><div style="margin-top:6px;">{n['icerik']}</div></div>""",
            unsafe_allow_html=True,
        )
        with nc2:
            if st.button("Sil", key=f"nsil_{n['id']}", use_container_width=True):
                c.execute("DELETE FROM notlar WHERE id=?", (n["id"],))
                c.commit()
                excel_kaydet()
                st.rerun()
        with st.expander(f"Düzenle — {n['baslik']}"):
            with st.form(f"ed_not_{n['id']}"):
                ey1, ey2 = st.columns(2)
                y_yazar = ey1.text_input("Ekip Üyesi", value=n["yazar"] or "", key=f"ny_{n['id']}")
                y_baslik = ey2.text_input("Başlık", value=n["baslik"] or "", key=f"nb_{n['id']}")
                y_icerik = st.text_area("Not", value=n["icerik"] or "", key=f"ni_{n['id']}")
                if st.form_submit_button("Değişiklikleri Kaydet", use_container_width=True) and y_icerik.strip():
                    c.execute(
                        "UPDATE notlar SET yazar=?, baslik=?, icerik=? WHERE id=?",
                        (y_yazar.strip() or "Ekip", y_baslik.strip() or "Not", y_icerik.strip(), n["id"]),
                    )
                    c.commit()
                    excel_kaydet()
                    st.rerun()

c.close()

alt_sol, alt_sag = st.columns([5, 2])
with alt_sol:
    st.markdown(
        f"""<div class='alt-not'>Çıkmadan önce verilerinizin <b>{EXCEL_PATH.name}</b> dosyasına kaydedildiğinden emin olun; açılışta buradan yüklenir.</div>""",
        unsafe_allow_html=True,
    )
with alt_sag:
    if st.button("Excel'e Kaydet", use_container_width=True, key="btn_excel_alt"):
        excel_kaydet()
        st.success(f"{EXCEL_PATH.name} kaydedildi.")