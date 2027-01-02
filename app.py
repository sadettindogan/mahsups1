from datetime import date, datetime
import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Mahsup Motoru", layout="wide")
st.title("GB Mahsup, Ters Çözüm Ana Para ve Gecikme Zammı Uygulaması")

GECIKME_URL = "https://gecikme1.streamlit.app/"
ANAPARA_URL = "https://anapara.streamlit.app/"

with st.expander("Hesaplama Ayarları", expanded=True):
    col1, col2, col3 = st.columns(3)
    varsayilan_yon = col1.radio(
        "İşaretsiz 'Fark' sütunu",
        ["Eksik (-)", "Fazla (+)"],
        help="Kopyala-yapıştırda renk bilgisi gelmezse yönü seçin.",
    )
    eksik_dusum_kurali = col2.selectbox(
        "Eksik kalemden düşülecek tutar",
        ["Ana Para", "Fazla Tutarı (Tamamı)"],
        help="Fazlalığı sıfırlarken eksik beyannamenin kalanından ana para mı yoksa fazla tutar mı düşülsün?",
    )
    aylik_oran = col3.number_input(
        "Varsayılan aylık oran (yer tutucu)",
        min_value=0.0,
        max_value=1.0,
        value=0.045,
        step=0.005,
        format="%.4f",
        help="Gerçek hesap fonksiyonunu bağlayana kadar ikili arama (bisection) için kullanılır.",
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


def hesapla_gecikme_zammi(ana_para: float, vade_tarihi: date, odeme_tarihi: date, oran: float) -> float:
    """
    Gerçek kullanımda gecikme1.streamlit.app hesap motoru ile değiştirin.
    """
    gun = max((odeme_tarihi - vade_tarihi).days, 0)
    if gun == 0 or ana_para <= 0:
        return 0.0
    return round(ana_para * oran * (gun / 30.0), 2)


def ters_cozum_anapara(
    hedef_fazla: float, vade_tarihi: date, odeme_tarihi: date, oran: float
) -> tuple[float, float]:
    """
    Fazlalığı sıfırlamak için ana_para + gecikme_zammi = hedef_fazla olacak
    (ana_para, gecikme_zammi) çiftini ikili arama ile bulur.
    Gerçek kullanımda anapara.streamlit.app ters çözüm fonksiyonu ile değiştirilebilir.
    """
    gun = max((odeme_tarihi - vade_tarihi).days, 0)
    if gun == 0 or hedef_fazla <= 0:
        return round(hedef_fazla, 2), 0.0

    lo, hi = 0.0, hedef_fazla
    for _ in range(60):
        mid = (lo + hi) / 2.0
        zam = hesapla_gecikme_zammi(mid, vade_tarihi, odeme_tarihi, oran)
        if mid + zam > hedef_fazla:
            hi = mid
        else:
            lo = mid

    ana_para = round(lo, 2)
    gecikme_zammi = round(hedef_fazla - ana_para, 2)
    return ana_para, gecikme_zammi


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

        detay_satirlari = []
        fazla_idx = 0

        for ex in eksikler:
            while ex["Kalan"] > 0 and fazla_idx < len(fazlalar):
                fa = fazlalar[fazla_idx]
                if fa["Kalan"] <= 0:
                    fazla_idx += 1
                    continue

                fazla_kullanilan = round(fa["Kalan"], 2)

                if ex["Tarih"] < fa["Tarih"]:
                    ana_para, gecikme_zammi = ters_cozum_anapara(
                        fazla_kullanilan, ex["Tarih"], fa["Tarih"], aylik_oran
                    )
                    tur = "Ters Çözüm (Ana Para + Gecikme Zammı)"
                    kaynak = f"{ANAPARA_URL} & {GECIKME_URL}"
                else:
                    ana_para = fazla_kullanilan
                    gecikme_zammi = 0.0
                    tur = "Tarih Eşit/Sonra (Zam Yok)"
                    kaynak = "-"

                dusulecek_eksik = ana_para if eksik_dusum_kurali == "Ana Para" else fazla_kullanilan
                dusulecek_eksik = min(dusulecek_eksik, ex["Kalan"])

                ex["Kalan"] = round(ex["Kalan"] - dusulecek_eksik, 2)
                fa["Kalan"] = 0.0
                fazla_idx += 1

                detay_satirlari.append({
                    "Eksik GB NO": ex["GB NO"],
                    "Eksik Tarih": ex["Tarih"],
                    "Fazla GB NO": fa["GB NO"],
                    "Fazla Tarih": fa["Tarih"],
                    "Sıfırlanan Fazla": fazla_kullanilan,
                    "Ana Para": ana_para,
                    "Gecikme Zammı": gecikme_zammi,
                    "Eksikten Düşülen": round(dusulecek_eksik, 2),
                    "Eksik Kalan": ex["Kalan"],
                    "Tür": tur,
                    "Kaynak": kaynak,
                })

        detay_df = pd.DataFrame(detay_satirlari)
        ozet_df = pd.DataFrame(
            [
                {
                    "GB NO": x["GB NO"],
                    "Tip": "Eksik",
                    "Tarih": x["Tarih"],
                    "İlk Tutar": x["Ilk_Tutar"],
                    "Mahsup Edilen": round(x["Ilk_Tutar"] - x["Kalan"], 2),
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
                    "Mahsup Edilen": round(x["Ilk_Tutar"] - x["Kalan"], 2),
                    "Kalan": x["Kalan"],
                }
                for x in fazlalar
            ]
        )

        st.subheader("1. Mahsup Detayı (Hangi Beyannameden Ne Kadar)")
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
