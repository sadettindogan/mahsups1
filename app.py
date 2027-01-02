from dataclasses import dataclass
from datetime import date, datetime
import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Mahsup Motoru", layout="wide")
st.title("GB Mahsup, Gecikme Zammı ve Ana Para Uygulaması")

GECIKME_URL = "https://gecikme1.streamlit.app/"
ANAPARA_URL = "https://anapara.streamlit.app/"

with st.expander("Hesaplama Parametreleri ve Kural", expanded=True):
    col1, col2, col3 = st.columns(3)
    varsayilan_yon = col1.radio(
        "İşaretsiz 'Fark' sütunu nasıl okunsun?",
        ["Eksik (-)", "Fazla (+)"],
        help="Kopyala-yapıştırda yazı rengi gelmezse varsayılan yönü seçin.",
    )
    esik_tutar = col2.number_input(
        "Küçük tutar / Ana Para eşiği (TL)",
        min_value=0.0,
        value=250.0,
        step=50.0,
        help="Parçalı mahsupta bu eşiğin altındaki kalemlerde ana para moduna geçmek için.",
    )
    mod_kurali = col3.selectbox(
        "Eksik < Fazla tarihinde hesaplama",
        ["Otomatik (Eşiğe göre Gecikme Zammı / Ana Para)", "Sadece Gecikme Zammı", "Sadece Ana Para"],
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

def hesapla_kalem(tutar: float, vade_tarihi: date, mahsup_tarihi: date, mod: str, esik: float) -> tuple[str, float, str]:
    """
    Gerçek kullanımda gecikme1 / anapara repolarındaki hesap fonksiyonunu
    veya önbellekli (SQLite/JSON) servis sonucunu buraya bağlayın.
    """
    gun = max((mahsup_tarihi - vade_tarihi).days, 0)
    if gun == 0:
        return "Yok", 0.0, "-"

    if mod == "Sadece Ana Para":
        tur, kaynak = "Ana Para", ANAPARA_URL
    elif mod == "Sadece Gecikme Zammı":
        tur, kaynak = "Gecikme Zammı", GECIKME_URL
    else:
        # Örnek kural: çok küçük tutarlı/parçalı mahsuplarda ana para, diğerlerinde gecikme zammı
        if tutar <= esik:
            tur, kaynak = "Ana Para", ANAPARA_URL
        else:
            tur, kaynak = "Gecikme Zammı", GECIKME_URL

    # Yer tutucu oran (örnek); gerçek tutar için gecikme1 / anapara motorunu çağırın
    oran = 0.045 if tur == "Gecikme Zammı" else 0.020
    hesaplanan = round(tutar * oran * (gun / 30.0), 2)
    return tur, hesaplanan, kaynak

def tablo_ayristir(text: str, eksik_varsayilan: bool) -> pd.DataFrame:
    df = pd.read_csv(io.StringIO(text), sep="\t", header=None, dtype=str)
    if df.shape[1] < 4:
        raise ValueError("En az 4 sütun gerekli: TS, GB NO, GB TARİH, Fark")
    df = df.iloc[:, :4].copy()
    df.columns = ["TS", "GB NO", "GB TARİH", "Fark"]
    df["Tarih"] = df["GB TARİH"].apply(parse_tr_date)
    df["Fark_Sayi"] = df["Fark"].apply(parse_tr_float)

    # Kullanıcı açıkça -/+ vermediyse varsayılan yönü uygula
    if not text.lstrip().startswith("-") and eksik_varsayilan and (df["Fark_Sayi"] > 0).all():
        df["Fark_Sayi"] = -df["Fark_Sayi"]
    return df

if st.button("Mahsup Yap", type="primary"):
    try:
        df = tablo_ayristir(raw_text, varsayilan_yon == "Eksik (-)")

        eksikler = [
            {
                "TS": r["TS"],
                "GB NO": r["GB NO"],
                "Tarih": r["Tarih"],
                "Kalan": round(abs(r["Fark_Sayi"]), 2),
                "Ilk_Tutar": round(abs(r["Fark_Sayi"]), 2),
            }
            for _, r in df[df["Fark_Sayi"] < 0].sort_values("Tarih").iterrows()
        ]
        fazlalar = [
            {
                "TS": r["TS"],
                "GB NO": r["GB NO"],
                "Tarih": r["Tarih"],
                "Kalan": round(r["Fark_Sayi"], 2),
                "Ilk_Tutar": round(r["Fark_Sayi"], 2),
            }
            for _, r in df[df["Fark_Sayi"] > 0].sort_values("Tarih").iterrows()
        ]

        detay_satirlari = []
        for ex in eksikler:
            for fa in fazlalar:
                if ex["Kalan"] <= 0:
                    break
                if fa["Kalan"] <= 0:
                    continue

                mahsup_tutar = round(min(ex["Kalan"], fa["Kalan"]), 2)
                if ex["Tarih"] < fa["Tarih"]:
                    tur, tutar_ek, kaynak = hesapla_kalem(
                        mahsup_tutar, ex["Tarih"], fa["Tarih"], mod_kurali, esik_tutar
                    )
                else:
                    tur, tutar_ek, kaynak = "Tarih Eşit/Sonra (Yok)", 0.0, "-"

                ex["Kalan"] = round(ex["Kalan"] - mahsup_tutar, 2)
                fa["Kalan"] = round(fa["Kalan"] - mahsup_tutar, 2)

                detay_satirlari.append({
                    "Eksik GB NO": ex["GB NO"],
                    "Eksik Tarih": ex["Tarih"],
                    "Fazla GB NO": fa["GB NO"],
                    "Fazla Tarih": fa["Tarih"],
                    "Mahsup Tutarı": mahsup_tutar,
                    "Hesap Türü": tur,
                    "Hesaplanan Tutar": tutar_ek,
                    "Kaynak": kaynak,
                })

        detay_df = pd.DataFrame(detay_satirlari)
        ozet_df = pd.DataFrame([
            {
                "GB NO": x["GB NO"],
                "Tip": "Eksik",
                "Tarih": x["Tarih"],
                "İlk Tutar": x["Ilk_Tutar"],
                "Mahsup Edilen": round(x["Ilk_Tutar"] - x["Kalan"], 2),
                "Kalan": x["Kalan"],
            }
            for x in eksikler
        ] + [
            {
                "GB NO": x["GB NO"],
                "Tip": "Fazla",
                "Tarih": x["Tarih"],
                "İlk Tutar": x["Ilk_Tutar"],
                "Mahsup Edilen": round(x["Ilk_Tutar"] - x["Kalan"], 2),
                "Kalan": x["Kalan"],
            }
            for x in fazlalar
        ])

        st.subheader("1. Hangi Beyannameden Ne Kadar Mahsup Yapıldı?")
        st.dataframe(detay_df, use_container_width=True)

        st.subheader("2. Beyanname Bazlı Kalan Özeti")
        st.dataframe(ozet_df, use_container_width=True)

        cikti = io.BytesIO()
        with pd.ExcelWriter(cikti, engine="openpyxl") as writer:
            detay_df.to_excel(writer, sheet_name="Mahsup_Detay", index=False)
            ozet_df.to_excel(writer, sheet_name="Ozet", index=False)
        st.download_button(
            "Excel Olarak İndir (.xlsx)",
            data=cikti.getvalue(),
            file_name="mahsup_sonuc.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Hata: {e}")
