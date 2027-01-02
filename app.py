from datetime import date, datetime
import io
import tempfile
import pandas as pd
import streamlit as st
from playwright.sync_api import sync_playwright

import hesap_motoru as _hm

st.set_page_config(page_title="Eksik Öncelikli Mahsup Motoru", layout="wide")
st.title("Eksik Öncelikli GB Mahsup Motoru")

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


if st.button("Mahsup Yap", type="primary"):
    try:
        df = tablo_ayristir(raw_text, varsayilan_yon == "Eksik (-)")

        eksikler = [
            {
                "TS": r["TS"],
                "GB NO": r["GB NO"],
                "Tarih": r["Tarih"],
                "Ilk_Tutar": round(abs(r["Fark_Sayi"]), 2),
                "Kalan": round(abs(r["Fark_Sayi"]), 2),
            }
            for _, r in df[df["Fark_Sayi"] < 0].sort_values("Tarih").iterrows()
        ]
        fazlalar = [
            {
                "TS": r["TS"],
                "GB NO": r["GB NO"],
                "Tarih": r["Tarih"],
                "Ilk_Tutar": round(r["Fark_Sayi"], 2),
                "Kalan": round(r["Fark_Sayi"], 2),
            }
            for _, r in df[df["Fark_Sayi"] > 0].sort_values("Tarih").iterrows()
        ]

        durum_kutusu = st.empty()
        tmp_dir = tempfile.mkdtemp()
        ref_state = {"sorgu_sayisi": 0, "ref_cache": {}}
        islemler = []
        ex_idx = 0
        fa_idx = 0
        adim = 0

        chromium_path = _hm.chromium_yolu_bul()
        launch_kwargs = dict(
            headless=True,
            args=[
                "--no-sandbox",
                "--disable-dev-shm-usage",
                "--disable-blink-features=AutomationControlled",
            ],
        )
        if chromium_path:
            launch_kwargs["executable_path"] = chromium_path

        with sync_playwright() as p:
            browser = p.chromium.launch(**launch_kwargs)
            context = browser.new_context(accept_downloads=True)
            page = _hm.gib_sayfa_ac(context)

            while ex_idx < len(eksikler):
                ex = eksikler[ex_idx]
                if ex["Kalan"] <= 0.005:
                    ex["Kalan"] = 0.0
                    ex_idx += 1
                    continue

                if fa_idx >= len(fazlalar):
                    break

                fa = fazlalar[fa_idx]
                if fa["Kalan"] <= 0.005:
                    fa["Kalan"] = 0.0
                    fa_idx += 1
                    continue

                adim += 1
                ex_kalan = round(ex["Kalan"], 2)
                fa_kalan = round(fa["Kalan"], 2)
                fa_tarih = fa["Tarih"]
                ex_tarih = ex["Tarih"]

                if fa_tarih <= ex_tarih:
                    mahsup_tutar = round(min(ex_kalan, fa_kalan), 2)
                    ana_para = mahsup_tutar
                    faiz = 0.0
                    fazladan_dusulen = mahsup_tutar

                    ex["Kalan"] = round(ex_kalan - mahsup_tutar, 2)
                    fa["Kalan"] = round(fa_kalan - mahsup_tutar, 2)

                    if ex["Kalan"] <= 0.005 and fa["Kalan"] <= 0.005:
                        ex["Kalan"] = 0.0
                        fa["Kalan"] = 0.0
                        durum = "Eksik ve Fazla Eşit Sıfırlandı (GİB Sorgusu Yok)"
                        ex_idx += 1
                        fa_idx += 1
                    elif ex["Kalan"] <= 0.005:
                        ex["Kalan"] = 0.0
                        durum = "Eksik Sıfırlandı (GİB Sorgusu Yok)"
                        ex_idx += 1
                    else:
                        fa["Kalan"] = 0.0
                        durum = "Fazla Sıfırlandı — Eksik Devam Ediyor (GİB Sorgusu Yok)"
                        fa_idx += 1
                else:
                    durum_kutusu.info(
                        f"🔄 Adım {adim}: {ex['GB NO']} ({ex_kalan:.2f} TL) için GİB gecikme zammı sorgulanıyor..."
                    )
                    faiz_tam, page = _hm.gecikme_hesapla(
                        context, page, tmp_dir, ref_state, ex_kalan, ex_tarih, fa_tarih
                    )
                    toplam_ihtiyac = round(ex_kalan + faiz_tam, 2)

                    if toplam_ihtiyac <= fa_kalan:
                        ana_para = ex_kalan
                        faiz = faiz_tam
                        fazladan_dusulen = toplam_ihtiyac
                        ex["Kalan"] = 0.0
                        fa["Kalan"] = round(fa_kalan - toplam_ihtiyac, 2)
                        durum = "Eksik Sıfırlandı (Tam Karşılama)"
                        ex_idx += 1
                    else:
                        durum_kutusu.info(
                            f"🔄 Adım {adim}: Fazla yetersiz ({fa_kalan:.2f} TL). Ters çözüm ile ana para bulunuyor..."
                        )
                        ana_para, faiz, page = _hm.anapara_ters_cozum(
                            context, page, tmp_dir, ref_state, fa_kalan, ex_tarih, fa_tarih
                        )
                        fazladan_dusulen = fa_kalan
                        ex["Kalan"] = round(max(ex_kalan - ana_para, 0.0), 2)
                        fa["Kalan"] = 0.0
                        durum = "Fazla Sıfırlandı (Eksik Devam Ediyor)"
                        fa_idx += 1

                islemler.append({
                    "Adım": adim,
                    "Eksik GB NO": ex["GB NO"],
                    "Eksik Tarih": ex["Tarih"],
                    "Fazla GB NO": fa["GB NO"],
                    "Fazla Tarih": fa["Tarih"],
                    "Eksik Önceki": ex_kalan,
                    "Fazla Önceki": fa_kalan,
                    "Mahsup Ana Para": ana_para,
                    "Faiz / Zam": faiz,
                    "Fazladan Düşülen": fazladan_dusulen,
                    "Eksik Kalan": ex["Kalan"],
                    "Fazla Kalan": fa["Kalan"],
                    "Durum": durum,
                })

            browser.close()

        durum_kutusu.success(
            f"✅ Mahsup tamamlandı (Toplam {ref_state['sorgu_sayisi']} GİB sorgusu)."
        )

        islem_df = pd.DataFrame(islemler)
        ozet_df = pd.DataFrame(
            [
                {
                    "GB NO": x["GB NO"],
                    "Tip": "Eksik",
                    "Tarih": x["Tarih"],
                    "İlk Tutar": x["Ilk_Tutar"],
                    "Kalan": x["Kalan"],
                }
                for x in eksikler
            ]
            + [
                {
                    "GB NO": x["GB NO"],
                    "Tip": "Fazla",
                    "Tarih": x["Tarih"],
                    "İlk Tutar": x["Ilk_Tutar"],
                    "Kalan": x["Kalan"],
                }
                for x in fazlalar
            ]
        )

        st.subheader("Mahsup İşlemleri (Alt Alta)")
        st.dataframe(islem_df, use_container_width=True)

        st.subheader("Beyanname Kalan Özeti")
        st.dataframe(ozet_df, use_container_width=True)

        cikti = io.BytesIO()
        with pd.ExcelWriter(cikti, engine="openpyxl") as writer:
            islem_df.to_excel(writer, sheet_name="Mahsup_Adimlari", index=False)
            ozet_df.to_excel(writer, sheet_name="Kalan_Ozet", index=False)
        st.download_button(
            "Excel Olarak İndir (.xlsx)",
            data=cikti.getvalue(),
            file_name="eksik_oncelikli_mahsup.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Hata: {e}")
