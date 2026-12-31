import io
from dataclasses import dataclass, field
from datetime import date, datetime
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Mahsup1 - Mahsup ve Gecikme Zammı", page_icon="📊", layout="wide")


@dataclass
class EksikOdeme:
    beyanname_no: str
    beyanname_tarihi: date
    ana_para: float
    faiz: float = 0.0
    kalan_ana_para: float = field(init=False)

    def __post_init__(self) -> None:
        self.kalan_ana_para = float(self.ana_para)


@dataclass
class FazlaOdeme:
    beyanname_no: str
    odenen_tarih: date
    ana_para: float
    faiz: float = 0.0
    kalan_ana_para: float = field(init=False)

    def __post_init__(self) -> None:
        self.kalan_ana_para = float(self.ana_para)


def parse_tr_date(value: str) -> date:
    s = str(value).strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Geçersiz tarih formatı: {s}")


def parse_tr_number(value) -> float:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    s = str(value).strip()
    if not s:
        return 0.0
    s = s.replace("TL", "").replace("₺", "").replace(" ", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    return float(s)


def hesapla_gecikme_zammi(
    baslangic: date, bitis: date, tutar: float, aylik_oran: float
) -> tuple[float, int]:
    """
    6183 sayılı Kanun mantığına benzer şekilde iki tarih arasındaki
    gün/ay bazlı gecikme zammını hesaplar.
    """
    if bitis <= baslangic or tutar <= 0:
        return 0.0, 0
    gun_farki = (bitis - baslangic).days
    zam = tutar * (aylik_oran / 100.0 / 30.0) * gun_farki
    return round(zam, 2), gun_farki


def excel_metnini_ayristir(tsv_text: str) -> tuple[list[EksikOdeme], list[FazlaOdeme]]:
    """
    Excel'den kopyalanan 8 sütunlu yapıyı ayrıştırır:
    0: Eksik beyanname no | 1: Eksik beyanname tarihi | 2: Eksik Ana para | 3: Eksik Faiz
    4: Fazla beyanname no | 5: Fazla ödenen tarih     | 6: Fazla Ana para | 7: Fazla Faiz
    """
    eksikler: list[EksikOdeme] = []
    fazlalar: list[FazlaOdeme] = []

    for raw_line in tsv_text.splitlines():
        if not raw_line.strip():
            continue
        cols = raw_line.split("	")
        while len(cols) < 8:
            cols.append("")

        first_cell = cols[0].strip().lower()
        fifth_cell = cols[4].strip().lower()
        if "eksik" in first_cell or "beyanname" in first_cell or "fazla" in fifth_cell:
            continue

        e_no = cols[0].strip()
        e_tarih = cols[1].strip()
        if e_no and e_tarih:
            eksikler.append(
                EksikOdeme(
                    beyanname_no=e_no,
                    beyanname_tarihi=parse_tr_date(e_tarih),
                    ana_para=parse_tr_number(cols[2]),
                    faiz=parse_tr_number(cols[3]),
                )
            )

        f_no = cols[4].strip()
        f_tarih = cols[5].strip()
        if f_no and f_tarih:
            fazlalar.append(
                FazlaOdeme(
                    beyanname_no=f_no,
                    odenen_tarih=parse_tr_date(f_tarih),
                    ana_para=parse_tr_number(cols[6]),
                    faiz=parse_tr_number(cols[7]),
                )
            )

    return eksikler, fazlalar


def mahsup_yap(
    borclar: list[EksikOdeme], alacaklar: list[FazlaOdeme], aylik_oran: float
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    satirlar = []
    sirano = 1
    alacak_idx = 0

    for borc in borclar:
        while borc.kalan_ana_para > 0 and alacak_idx < len(alacaklar):
            alacak = alacaklar[alacak_idx]
            if alacak.kalan_ana_para <= 0:
                alacak_idx += 1
                continue

            mahsup_tutari = min(borc.kalan_ana_para, alacak.kalan_ana_para)
            gecikme_zammi, gun_farki = hesapla_gecikme_zammi(
                borc.beyanname_tarihi, alacak.odenen_tarih, mahsup_tutari, aylik_oran
            )

            borc.kalan_ana_para = round(borc.kalan_ana_para - mahsup_tutari, 2)
            alacak.kalan_ana_para = round(alacak.kalan_ana_para - mahsup_tutari, 2)

            satirlar.append(
                {
                    "Sıra No": sirano,
                    "Borç Beyanname": borc.beyanname_no,
                    "Borç Tarihi": borc.beyanname_tarihi.strftime("%d.%m.%Y"),
                    "Alacak Beyanname": alacak.beyanname_no,
                    "Alacak Tarihi": alacak.odenen_tarih.strftime("%d.%m.%Y"),
                    "Gün Farkı": gun_farki,
                    "Mahsup Edilen Tutar": round(mahsup_tutari, 2),
                    "Gecikme Zammı": gecikme_zammi,
                    "Kalan Borç": borc.kalan_ana_para,
                }
            )
            sirano += 1

            if alacak.kalan_ana_para == 0:
                alacak_idx += 1

    detay_df = pd.DataFrame(satirlar)
    borc_ozet_df = pd.DataFrame(
        [
            {
                "Beyanname No": b.beyanname_no,
                "Beyanname Tarihi": b.beyanname_tarihi.strftime("%d.%m.%Y"),
                "Ana Para": round(b.ana_para, 2),
                "Faiz": round(b.faiz, 2),
                "Kalan Borç": round(b.kalan_ana_para, 2),
                "Durum": "KAPANDI" if b.kalan_ana_para == 0 else "AÇIK",
            }
            for b in borclar
        ]
    )
    alacak_ozet_df = pd.DataFrame(
        [
            {
                "Beyanname No": a.beyanname_no,
                "Ödenen Tarih": a.odenen_tarih.strftime("%d.%m.%Y"),
                "Ana Para": round(a.ana_para, 2),
                "Kullanılan": round(a.ana_para - a.kalan_ana_para, 2),
                "Kalan Alacak": round(a.kalan_ana_para, 2),
                "Durum": "TAMAMI KULLANILDI"
                if a.kalan_ana_para == 0
                else ("KISMİ KULLANILDI" if a.kalan_ana_para < a.ana_para else "BEKLEMEDE"),
            }
            for a in alacaklar
        ]
    )
    return detay_df, borc_ozet_df, alacak_ozet_df


def to_excel_bytes(
    detay_df: pd.DataFrame, borc_ozet_df: pd.DataFrame, alacak_ozet_df: pd.DataFrame
) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        detay_df.to_excel(writer, index=False, sheet_name="Mahsup Detay")
        borc_ozet_df.to_excel(writer, index=False, sheet_name="Eksik Ödeme Özet")
        alacak_ozet_df.to_excel(writer, index=False, sheet_name="Fazla Ödeme Özet")
    return output.getvalue()


ORNEK_VERI = """Eksik ödeme				Fazla ödeme			
beyanname no	beyanname tarihi	Ana para	Faiz	beyanname no	ödenen tarih	Ana para	Faiz
Ex100	1.11.2024	500	0	Ex101	3.01.2025	50	0
				Ex102	10.02.2025	100	0
				Ex103	20.03.2025	150	0
				Ex104	20.04.2025	300	0"""

st.title("Mahsup1 — Excel Entegreli Mahsup & Gecikme Zammı")
st.caption(
    "Excel'deki 8 sütunlu (Eksik ödeme | Fazla ödeme) tabloyu doğrudan aşağıya yapıştırıp "
    "mahsup sonucunu tekrar Excel'e yapıştırabilir veya .xlsx olarak indirebilirsiniz."
)

with st.sidebar:
    st.header("Hesaplama Ayarları")
    aylik_oran = st.number_input(
        "Aylık Gecikme Zammı Oranı (%)",
        min_value=0.0,
        max_value=20.0,
        value=4.5,
        step=0.1,
        help="gecikme1.streamlit.app oranıyla uyumlu olacak şekilde aylık oranı ayarlayabilirsiniz.",
    )
    st.markdown("Harici referans: [gecikme1.streamlit.app](https://gecikme1.streamlit.app/)")

raw_input = st.text_area(
    "Excel'den kopyalayıp buraya yapıştırın (Ctrl+V):",
    value=ORNEK_VERI,
    height=200,
)

if st.button("Mahsup Hesapla", type="primary"):
    try:
        borclar, alacaklar = excel_metnini_ayristir(raw_input)
        if not borclar or not alacaklar:
            st.warning("En az bir Eksik Ödeme ve bir Fazla Ödeme satırı bulunmalıdır.")
        else:
            detay_df, borc_ozet_df, alacak_ozet_df = mahsup_yap(borclar, alacaklar, aylik_oran)

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Toplam Borç", f"{borc_ozet_df['Ana Para'].sum():,.2f} TL")
            c2.metric("Toplam Mahsup", f"{detay_df['Mahsup Edilen Tutar'].sum():,.2f} TL")
            c3.metric("Toplam Gecikme Zammı", f"{detay_df['Gecikme Zammı'].sum():,.2f} TL")
            c4.metric("Kalan Fazla Ödeme", f"{alacak_ozet_df['Kalan Alacak'].sum():,.2f} TL")

            st.subheader("Mahsup Detay Tablosu")
            st.dataframe(detay_df, use_container_width=True, hide_index=True)

            col_l, col_r = st.columns(2)
            with col_l:
                st.subheader("Eksik Ödeme Özeti")
                st.dataframe(borc_ozet_df, use_container_width=True, hide_index=True)
            with col_r:
                st.subheader("Fazla Ödeme Özeti")
                st.dataframe(alacak_ozet_df, use_container_width=True, hide_index=True)

            st.subheader("Excel'e Yapıştırmak İçin Kopyalanabilir Çıktı (TSV)")
            st.caption("Sağ üstteki kopyala simgesine tıklayıp doğrudan Excel'e yapıştırabilirsiniz.")
            tsv_output = detay_df.to_csv(sep="	", index=False)
            st.code(tsv_output, language="text")

            excel_data = to_excel_bytes(detay_df, borc_ozet_df, alacak_ozet_df)
            st.download_button(
                label="Sonucu Excel (.xlsx) Olarak İndir",
                data=excel_data,
                file_name="mahsup1_sonuc.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    except Exception as e:
        st.error(f"İşlem sırasında bir hata oluştu: {e}")
