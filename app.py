from datetime import date, datetime
import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Dinamik Mahsup Motoru", layout="wide")
st.title("Dinamik GB Mahsup Motoru (Adım Adım Ters Çözüm)")

GECIKME_URL = "https://gecikme1.streamlit.app/"
ANAPARA_URL = "https://anapara.streamlit.app/"

with st.expander("Hesaplama Ayarları", expanded=True):
    col1, col2, col3 = st.columns(3)
    varsayilan_yon = col1.radio(
        "İşaretsiz 'Fark' sütunu",
        ["Eksik (-)", "Fazla (+)"],
        help="Kopyala-yapıştırda renk bilgisi gelmezse yönü seçin.",
    )
    aylik_oran = col2.number_input(
        "Varsayılan aylık oran (yer tutucu)",
        min_value=0.0,
        max_value=1.0,
        value=0.045,
        step=0.005,
        format="%.4f",
        help="Gerçek hesap modülünü bağlayana kadar kullanılır.",
    )
    max_adim = col3.number_input(
        "Güvenlik adım limiti",
        min_value=10,
        max_value=10000,
        value=1000,
        step=50,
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


def hesapla_faiz_zam(ana_para: float, vade_tarihi: date, odeme_tarihi: date, oran: float) -> float:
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
    ana_para + faiz(ana_para) <= hedef_fazla olacak en yüksek ana_para'yı bulur.
    Gerçek kullanımda anapara.streamlit.app ters çözüm fonksiyonu ile değiştirilebilir.
    """
    gun = max((odeme_tarihi - vade_tarihi).days, 0)
    if gun == 0 or hedef_fazla <= 0:
        return round(hedef_fazla, 2), 0.0

    lo, hi = 0.0, hedef_fazla
    for _ in range(60):
        mid = (lo + hi) / 2.0
        faiz = hesapla_faiz_zam(mid, vade_tarihi, odeme_tarihi, oran)
        if mid + faiz > hedef_fazla:
            hi = mid
        else:
            lo = mid

    ana_para = round(lo, 2)
    faiz = round(hedef_fazla - ana_para, 2)
    return ana_para, faiz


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

        islemler = []
        ex_idx = 0
        fa_idx = 0
        adim = 0

        while ex_idx < len(eksikler) and fa_idx < len(fazlalar) and adim < max_adim:
            ex = eksikler[ex_idx]
            fa = fazlalar[fa_idx]

            if ex["Kalan"] <= 0.005:
                ex_idx += 1
                continue
            if fa["Kalan"] <= 0.005:
                fa_idx += 1
                continue

            adim += 1
            ex_kalan = round(ex["Kalan"], 2)
            fa_kalan = round(fa["Kalan"], 2)

            if ex["Tarih"] < fa["Tarih"]:
                faiz_tam = hesapla_faiz_zam(ex_kalan, ex["Tarih"], fa["Tarih"], aylik_oran)
                toplam_ihtiyac = round(ex_kalan + faiz_tam, 2)

                if toplam_ihtiyac <= fa_kalan:
                    # Fazla ödeme, kalan eksiğin ana para + faizini karşılıyor
                    ana_para = ex_kalan
                    faiz = faiz_tam
                    fazladan_dusulen = toplam_ihtiyac
                    ex["Kalan"] = 0.0
                    fa["Kalan"] = round(fa_kalan - toplam_ihtiyac, 2)
                    durum = "Eksik Kapandı (Tam Karşılama)"
                    kaynak = GECIKME_URL
                    ex_idx += 1
                    if fa["Kalan"] <= 0.005:
                        fa["Kalan"] = 0.0
                        fa_idx += 1
                else:
                    # Fazla ödeme yetersiz: fazlayı sıfırlamak için ters çözüm ile ana para bul
                    ana_para, faiz = ters_cozum_anapara(
                        fa_kalan, ex["Tarih"], fa["Tarih"], aylik_oran
                    )
                    fazladan_dusulen = fa_kalan
                    ex["Kalan"] = round(ex_kalan - ana_para, 2)
                    fa["Kalan"] = 0.0
                    durum = "Fazla Sıfırlandı (Ters Çözüm Ana Para)"
                    kaynak = f"{ANAPARA_URL} & {GECIKME_URL}"
                    fa_idx += 1
            else:
                # Tarih eşit veya fazla daha erken: faiz/zam yok, doğrudan mahsup
                if ex_kalan <= fa_kalan:
                    ana_para = ex_kalan
                    faiz = 0.0
                    fazladan_dusulen = ex_kalan
                    ex["Kalan"] = 0.0
                    fa["Kalan"] = round(fa_kalan - ex_kalan, 2)
                    durum = "Eksik Kapandı (Zam Yok)"
                    ex_idx += 1
                    if fa["Kalan"] <= 0.005:
                        fa["Kalan"] = 0.0
                        fa_idx += 1
                else:
                    ana_para = fa_kalan
                    faiz = 0.0
                    fazladan_dusulen = fa_kalan
                    ex["Kalan"] = round(ex_kalan - fa_kalan, 2)
                    fa["Kalan"] = 0.0
                    durum = "Fazla Sıfırlandı (Zam Yok)"
                    fa_idx += 1
                kaynak = "-"

            islemler.append({
                "Adım": adim,
                "Eksik GB NO": ex["GB NO"],
                "Eksik Tarih": ex["Tarih"],
                "Fazla GB NO": fa["GB NO"],
                "Fazla Tarih": fa["Tarih"],
                "Fazla Önceki": fa_kalan,
                "Mahsup Ana Para": ana_para,
                "Faiz / Zam": faiz,
                "Fazladan Düşülen": fazladan_dusulen,
                "Fazla Kalan": fa["Kalan"],
                "Eksik Kalan": ex["Kalan"],
                "Durum": durum,
                "Kaynak": kaynak,
            })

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
            file_name="dinamik_mahsup.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Hata: {e}")
