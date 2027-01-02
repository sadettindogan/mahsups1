from datetime import date, datetime
import io
import json
import os
import tempfile
import time
import pandas as pd
import requests
import streamlit as st

try:
    import hesap_motoru as _hm
except ImportError:
    _hm = None

st.set_page_config(page_title="Eksik Öncelikli Mahsup Motoru", layout="wide")
st.title("Eksik Öncelikli GB Mahsup Motoru")

GECIKME_URL = "https://gecikme1.streamlit.app/"
ANAPARA_URL = "https://anapara.streamlit.app/"

GECIKME_API = st.secrets.get("GECIKME_API_URL", os.getenv("GECIKME_API_URL", "")).strip()
ANAPARA_API = st.secrets.get("ANAPARA_API_URL", os.getenv("ANAPARA_API_URL", "")).strip()

varsayilan_yon = st.radio(
    "İşaretsiz 'Fark' sütunu",
    ["Eksik (-)", "Fazla (+)"],
    horizontal=True,
)

varsayilan_metin = (
    "51\t25341300EX00098381\t6.02.2025\t-5003,29\n"
    "50\t25341300EX00103779\t7.02.2025\t-3513,49\n"
    "49\t25341300EX00112550\t11.02.2025\t-7907,48\n"
    "48\t25341300EX00119461\t13.02.2025\t8000,00\n"
    "47\t25341300EX00136174\t19.02.2025\t1200,00"
)

raw_text = st.text_area(
    "Excel'den kopyalayıp yapıştırın (TS, GB NO, GB TARİH, Fark)",
    value=varsayilan_metin,
    height=180,
)


def parse_tr_float(val) -> float:
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    return float(s)


def parse_tr_date(val) -> date:
    if isinstance(val, (datetime, date)):
        return val.date() if isinstance(val, datetime) else val
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(val).strip(), fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Tarih okunamadı: {val}")


def tablo_ayristir(text: str, eksik_varsayilan: bool) -> pd.DataFrame:
    df = pd.read_csv(io.StringIO(text), sep="\t", header=None, dtype=str)
    if df.shape[1] < 4:
        raise ValueError("En az 4 sütun gerekli: TS, GB NO, GB TARİH, Fark")
    df = df.iloc[:, :4].copy()
    df.columns = ["TS", "GB NO", "GB TARİH", "Fark"]
    df["Tarih"] = df["GB TARİH"].apply(parse_tr_date)
    df["Fark_Sayi"] = df["Fark"].apply(parse_tr_float)

    has_sign = any(str(v).strip().startswith(("+", "-")) for v in df["Fark"])
    if not has_sign and eksik_varsayilan:
        df["Fark_Sayi"] = -df["Fark_Sayi"].abs()
    return df


def _oturum_baslat():
    if "durum" not in st.session_state:
        st.session_state.durum = None
    if "sonuc_cache" not in st.session_state:
        st.session_state.sonuc_cache = {}
    if "ref_state" not in st.session_state:
        st.session_state.ref_state = {"sorgu_sayisi": 0, "ref_cache": {}}
    if "rate_limit_until" not in st.session_state:
        st.session_state.rate_limit_until = 0.0
    if "devam_sorusu_acik" not in st.session_state:
        st.session_state.devam_sorusu_acik = False


def _excel_bytes_olustur(durum: dict, not_metni: str = "") -> bytes:
    islem_df = pd.DataFrame(durum["islemler"])
    ozet_df = pd.DataFrame(
        [
            {
                "GB NO": x["GB NO"],
                "Tip": "Eksik",
                "Tarih": x["Tarih"].isoformat(),
                "İlk Tutar": x["Ilk_Tutar"],
                "Kalan": x["Kalan"],
            }
            for x in durum["eksikler"]
        ]
        + [
            {
                "GB NO": x["GB NO"],
                "Tip": "Fazla",
                "Tarih": x["Tarih"].isoformat(),
                "İlk Tutar": x["Ilk_Tutar"],
                "Kalan": x["Kalan"],
            }
            for x in durum["fazlalar"]
        ]
    )
    paket_json = json.dumps(
        {
            "ex_idx": durum["ex_idx"],
            "fa_idx": durum["fa_idx"],
            "adim": durum["adim"],
            "sonuc_cache": st.session_state.sonuc_cache,
            "ref_cache": {
                f"{k[0]}|{k[1]}": v for k, v in st.session_state.ref_state["ref_cache"].items()
            },
            "not": not_metni,
        },
        ensure_ascii=False,
    )
    cikti = io.BytesIO()
    with pd.ExcelWriter(cikti, engine="openpyxl") as writer:
        islem_df.to_excel(writer, sheet_name="Mahsup_Adimlari", index=False)
        ozet_df.to_excel(writer, sheet_name="Kalan_Ozet", index=False)
        pd.DataFrame([{"Durum_Paketi": paket_json}]).to_excel(
            writer, sheet_name="Durum_Paketi", index=False
        )
    return cikti.getvalue()


def _gib_gecikme(ana_para: float, vade: date, odeme: date) -> float:
    key = f"gz|{ana_para:.2f}|{vade.isoformat()}|{odeme.isoformat()}"
    if key in st.session_state.sonuc_cache:
        return float(st.session_state.sonuc_cache[key])

    if _hm is not None and hasattr(_hm, "gecikme_hesapla"):
        tmp_dir = tempfile.mkdtemp()
        p, browser, context, page = _hm._playwright_baslat()
        try:
            zam, _ = _hm.gecikme_hesapla(
                context, page, tmp_dir, st.session_state.ref_state, ana_para, vade, odeme
            )
            st.session_state.sonuc_cache[key] = float(zam)
            return float(zam)
        finally:
            try:
                browser.close()
                p.stop()
            except Exception:
                pass

    if GECIKME_API:
        resp = requests.post(
            GECIKME_API,
            json={"tutar": ana_para, "vade": vade.isoformat(), "odeme": odeme.isoformat()},
            timeout=30,
        )
        resp.raise_for_status()
        zam = float(resp.json()["gecikme_zammi"])
        st.session_state.sonuc_cache[key] = zam
        return zam

    raise RuntimeError(f"Gecikme zammı motoru bağlı değil ({GECIKME_URL}).")


def _gib_anapara(hedef_fazla: float, vade: date, odeme: date) -> tuple[float, float]:
    key = f"ap|{hedef_fazla:.2f}|{vade.isoformat()}|{odeme.isoformat()}"
    if key in st.session_state.sonuc_cache:
        a, z = st.session_state.sonuc_cache[key]
        return float(a), float(z)

    if _hm is not None and hasattr(_hm, "anapara_ters_cozum"):
        tmp_dir = tempfile.mkdtemp()
        p, browser, context, page = _hm._playwright_baslat()
        try:
            ana_para, zam, _ = _hm.anapara_ters_cozum(
                context, page, tmp_dir, st.session_state.ref_state, hedef_fazla, vade, odeme
            )
            st.session_state.sonuc_cache[key] = [float(ana_para), float(zam)]
            return float(ana_para), float(zam)
        finally:
            try:
                browser.close()
                p.stop()
            except Exception:
                pass

    if ANAPARA_API:
        resp = requests.post(
            ANAPARA_API,
            json={"toplam": hedef_fazla, "vade": vade.isoformat(), "odeme": odeme.isoformat()},
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        ana_para = float(data["ana_para"])
        zam = float(data.get("gecikme_zammi", hedef_fazla - ana_para))
        st.session_state.sonuc_cache[key] = [ana_para, zam]
        return ana_para, zam

    raise RuntimeError(f"Ana para motoru bağlı değil ({ANAPARA_URL}).")


def _tek_adim_calistir(durum: dict) -> bool:
    eksikler = durum["eksikler"]
    fazlalar = durum["fazlalar"]

    while durum["ex_idx"] < len(eksikler) and eksikler[durum["ex_idx"]]["Kalan"] <= 0.005:
        eksikler[durum["ex_idx"]]["Kalan"] = 0.0
        durum["ex_idx"] += 1

    while durum["fa_idx"] < len(fazlalar) and fazlalar[durum["fa_idx"]]["Kalan"] <= 0.005:
        fazlalar[durum["fa_idx"]]["Kalan"] = 0.0
        durum["fa_idx"] += 1

    if durum["ex_idx"] >= len(eksikler) or durum["fa_idx"] >= len(fazlalar):
        return False

    ex = eksikler[durum["ex_idx"]]
    fa = fazlalar[durum["fa_idx"]]
    durum["adim"] += 1
    ex_kalan = round(ex["Kalan"], 2)
    fa_kalan = round(fa["Kalan"], 2)

    if ex["Tarih"] < fa["Tarih"]:
        faiz_tam = round(_gib_gecikme(ex_kalan, ex["Tarih"], fa["Tarih"]), 2)
        toplam_ihtiyac = round(ex_kalan + faiz_tam, 2)

        if toplam_ihtiyac <= fa_kalan:
            ana_para = ex_kalan
            faiz = faiz_tam
            fazladan_dusulen = toplam_ihtiyac
            ex["Kalan"] = 0.0
            fa["Kalan"] = round(fa_kalan - toplam_ihtiyac, 2)
            durum_metni = "Eksik Sıfırlandı (Tam Karşılama)"
            kaynak = GECIKME_URL
            durum["ex_idx"] += 1
        else:
            ana_para, faiz = _gib_anapara(fa_kalan, ex["Tarih"], fa["Tarih"])
            ana_para = round(ana_para, 2)
            faiz = round(faiz, 2)
            fazladan_dusulen = fa_kalan
            ex["Kalan"] = round(max(ex_kalan - ana_para, 0.0), 2)
            fa["Kalan"] = 0.0
            durum_metni = "Fazla Sıfırlandı (Eksik Devam Ediyor)"
            kaynak = f"{ANAPARA_URL} & {GECIKME_URL}"
            durum["fa_idx"] += 1
    else:
        if ex_kalan <= fa_kalan:
            ana_para = ex_kalan
            faiz = 0.0
            fazladan_dusulen = ex_kalan
            ex["Kalan"] = 0.0
            fa["Kalan"] = round(fa_kalan - ex_kalan, 2)
            durum_metni = "Eksik Sıfırlandı (Zam Yok)"
            durum["ex_idx"] += 1
        else:
            ana_para = fa_kalan
            faiz = 0.0
            fazladan_dusulen = fa_kalan
            ex["Kalan"] = round(ex_kalan - fa_kalan, 2)
            fa["Kalan"] = 0.0
            durum_metni = "Fazla Sıfırlandı (Eksik Devam Ediyor, Zam Yok)"
            durum["fa_idx"] += 1
        kaynak = "-"

    durum["islemler"].append({
        "Adım": durum["adim"],
        "Eksik GB NO": ex["GB NO"],
        "Eksik Tarih": ex["Tarih"].isoformat(),
        "Fazla GB NO": fa["GB NO"],
        "Fazla Tarih": fa["Tarih"].isoformat(),
        "Eksik Önceki": ex_kalan,
        "Fazla Önceki": fa_kalan,
        "Mahsup Ana Para": ana_para,
        "Faiz / Zam": faiz,
        "Fazladan Düşülen": fazladan_dusulen,
        "Eksik Kalan": ex["Kalan"],
        "Fazla Kalan": fa["Kalan"],
        "Durum": durum_metni,
        "Kaynak": kaynak,
    })
    return True


_oturum_baslat()

col1, col2 = st.columns(2)
with col1:
    baslat = st.button("Sıfırdan Başlat (1. Adımı Çalıştır)", type="primary")
with col2:
    sifirla = st.button("Oturumu Temizle")

if sifirla:
    st.session_state.durum = None
    st.session_state.devam_sorusu_acik = False
    st.rerun()

if baslat:
    try:
        df = tablo_ayristir(raw_text, varsayilan_yon == "Eksik (-)")
        st.session_state.durum = {
            "eksikler": [
                {
                    "TS": r["TS"],
                    "GB NO": r["GB NO"],
                    "Tarih": r["Tarih"],
                    "Ilk_Tutar": round(abs(r["Fark_Sayi"]), 2),
                    "Kalan": round(abs(r["Fark_Sayi"]), 2),
                }
                for _, r in df[df["Fark_Sayi"] < 0].sort_values("Tarih").iterrows()
            ],
            "fazlalar": [
                {
                    "TS": r["TS"],
                    "GB NO": r["GB NO"],
                    "Tarih": r["Tarih"],
                    "Ilk_Tutar": round(r["Fark_Sayi"], 2),
                    "Kalan": round(r["Fark_Sayi"], 2),
                }
                for _, r in df[df["Fark_Sayi"] > 0].sort_values("Tarih").iterrows()
            ],
            "islemler": [],
            "ex_idx": 0,
            "fa_idx": 0,
            "adim": 0,
        }
        devam_var = _tek_adim_calistir(st.session_state.durum)
        st.session_state.devam_sorusu_acik = devam_var
    except Exception as e:
        if _hm is not None and isinstance(e, _hm.GibRateLimitError):
            st.session_state.rate_limit_until = time.time() + 180
        st.error(f"Hata: {e}")

durum = st.session_state.durum
if durum is not None:
    if st.session_state.rate_limit_until > time.time():
        kalan_sn = int(st.session_state.rate_limit_until - time.time())
        st.warning(f"GİB rate limit bekleme süresi: {kalan_sn} sn")

    if st.session_state.devam_sorusu_acik:
        st.info("Bu adım tamamlandı ve checkpoint hazır. Devam edelim mi?")
        if st.button("Devam Et (Sonraki 1 Adım)", type="primary"):
            try:
                devam_var = _tek_adim_calistir(durum)
                st.session_state.devam_sorusu_acik = devam_var
                st.rerun()
            except Exception as e:
                if _hm is not None and isinstance(e, _hm.GibRateLimitError):
                    st.session_state.rate_limit_until = time.time() + 180
                st.error(f"Hata: {e}")

    st.subheader("Mahsup İşlemleri (Alt Alta)")
    st.dataframe(pd.DataFrame(durum["islemler"]), use_container_width=True)

    ozet_df = pd.DataFrame(
        [
            {
                "GB NO": x["GB NO"],
                "Tip": "Eksik",
                "Tarih": x["Tarih"],
                "İlk Tutar": x["Ilk_Tutar"],
                "Kalan": x["Kalan"],
            }
            for x in durum["eksikler"]
        ]
        + [
            {
                "GB NO": x["GB NO"],
                "Tip": "Fazla",
                "Tarih": x["Tarih"],
                "İlk Tutar": x["Ilk_Tutar"],
                "Kalan": x["Kalan"],
            }
            for x in durum["fazlalar"]
        ]
    )
    st.subheader("Beyanname Kalan Özeti")
    st.dataframe(ozet_df, use_container_width=True)

    st.download_button(
        "Checkpoint / Excel İndir (.xlsx)",
        data=_excel_bytes_olustur(durum),
        file_name="eksik_oncelikli_mahsup_checkpoint.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
