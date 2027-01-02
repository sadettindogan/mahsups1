from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturesTimeoutError
from datetime import date, datetime
import io
import json
import os
import tempfile
import time
import pandas as pd
import streamlit as st
from playwright.sync_api import sync_playwright

import hesap_motoru as _hm

MAX_SATIR = 20
GECIKME_TIMEOUT_SN = 75       # Normal sorgu için sert üst sınır
TERS_COZUM_TIMEOUT_SN = 150    # Ters çözüm için sert üst sınır
MAX_DENEME = 1                 # Uzun beklemeyi önlemek için varsayılan deneme sayısı
CHECKPOINT_DIR = os.path.join(tempfile.gettempdir(), "gb_mahsup_checkpoints")
CHECKPOINT_PATH = os.path.join(CHECKPOINT_DIR, "son_paket.xlsx")

st.set_page_config(page_title="Eksik Öncelikli Mahsup Motoru", layout="wide")
st.title("Eksik Öncelikli GB Mahsup Motoru")

st.warning(
    "Uyarı: eksik ödeme önünde - işareti olacak şekilde, fazla ödemeye işaret olmadan girilmeli. "
    "Tutar verisi nokta (.) olmadan ondalık virgülle ve iki ondalık olacak şekilde girilmelidir. "
    f"Tek seferde en fazla {MAX_SATIR} satır önerilir; takılma olursa beklemeyi kesip "
    "kısmi Excel çıktısı üretir ve 'Devam İşlemi' ile kaldığınız yerden sürdürülür."
)

islem_tipi = st.radio(
    "İşlem Türü",
    ["İlk İşlem", "Devam İşlemi"],
    horizontal=True,
)

with st.expander("Zaman Aşımı Ayarları"):
    gecikme_timeout = int(
        st.number_input(
            "Normal sorgu sınırı (sn)",
            min_value=30,
            max_value=300,
            value=GECIKME_TIMEOUT_SN,
            step=15,
        )
    )
    ters_timeout = int(
        st.number_input(
            "Ters çözüm sınırı (sn)",
            min_value=45,
            max_value=600,
            value=TERS_COZUM_TIMEOUT_SN,
            step=15,
        )
    )
    max_deneme = int(
        st.number_input(
            "Adım başına maksimum deneme",
            min_value=1,
            max_value=3,
            value=MAX_DENEME,
            step=1,
        )
    )


def parse_tr_float(val) -> float:
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "")
    if "." in s:
        raise ValueError(f"Tutar nokta (.) içeremez: {val}")
    if "," in s:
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


def tablo_ayristir(text: str) -> pd.DataFrame:
    df = pd.read_csv(
        io.StringIO(text),
        sep="\t",
        header=None,
        dtype=str,
        skip_blank_lines=True,
    )
    df = df.dropna(how="all").reset_index(drop=True)
    if df.shape[1] < 4:
        raise ValueError("En az 4 sütun gerekli: TS, GB NO, GB TARİH, Fark")
    df = df.iloc[:, :4].copy()

    ilk_satir = [str(x).strip().upper() for x in df.iloc[0]]
    if "TARİH" in ilk_satir[2] or "TARIH" in ilk_satir[2] or "FARK" in ilk_satir[3]:
        df = df.iloc[1:].reset_index(drop=True)

    df.columns = ["TS", "GB NO", "GB TARİH", "Fark"]
    df["TS"] = df["TS"].fillna("").astype(str).str.strip()
    df["GB NO"] = df["GB NO"].fillna("").astype(str).str.strip()
    df["Tarih"] = df["GB TARİH"].apply(parse_tr_date)
    df["Fark_Sayi"] = df["Fark"].apply(parse_tr_float)
    return df


def _json_icin_temizle(obj):
    if isinstance(obj, dict):
        out = {}
        for k, v in obj.items():
            if isinstance(k, tuple):
                key_str = "__tuple__:" + json.dumps(
                    [_json_icin_temizle(x) for x in k], ensure_ascii=False
                )
            else:
                key_str = str(k)
            out[key_str] = _json_icin_temizle(v)
        return out
    if isinstance(obj, list):
        return [_json_icin_temizle(x) for x in obj]
    if isinstance(obj, tuple):
        return [_json_icin_temizle(x) for x in obj]
    if isinstance(obj, (date, datetime)):
        return obj.isoformat()
    return obj


def _cache_geri_yukle(obj):
    if isinstance(obj, dict):
        out = {}
        for k, v in obj.items():
            if isinstance(k, str) and k.startswith("__tuple__:"):
                key = tuple(_cache_geri_yukle(x) for x in json.loads(k[len("__tuple__:") :]))
            else:
                key = k
            out[key] = _cache_geri_yukle(v)
        return out
    if isinstance(obj, list):
        return [_cache_geri_yukle(x) for x in obj]
    return obj


def excel_paketi_olustur(
    islemler,
    eksikler,
    fazlalar,
    adim,
    ref_cache,
    duraklama_bilgisi=None,
) -> bytes:
    islem_kolonlari = [
        "Adım",
        "Eksik GB NO",
        "Eksik Tarih",
        "Fazla GB NO",
        "Fazla Tarih",
        "Eksik Önceki",
        "Fazla Önceki",
        "Mahsup Ana Para",
        "Faiz / Zam",
        "Fazladan Düşülen",
        "Eksik Kalan",
        "Fazla Kalan",
        "Durum",
    ]
    islem_df = pd.DataFrame(islemler, columns=islem_kolonlari)
    ozet_df = pd.DataFrame(
        [
            {
                "GB NO": x["GB NO"],
                "Tip": "Eksik",
                "Tarih": str(x["Tarih"]),
                "İlk Tutar": x["Ilk_Tutar"],
                "Kalan": x["Kalan"],
            }
            for x in eksikler
        ]
        + [
            {
                "GB NO": x["GB NO"],
                "Tip": "Fazla",
                "Tarih": str(x["Tarih"]),
                "İlk Tutar": x["Ilk_Tutar"],
                "Kalan": x["Kalan"],
            }
            for x in fazlalar
        ]
    )

    paket = {
        "adim": adim,
        "ref_cache": _json_icin_temizle(ref_cache),
        "islemler": _json_icin_temizle(islemler),
        "eksikler": [{**x, "Tarih": str(x["Tarih"])} for x in eksikler],
        "fazlalar": [{**x, "Tarih": str(x["Tarih"])} for x in fazlalar],
        "duraklama_bilgisi": duraklama_bilgisi,
    }
    durum_df = pd.DataFrame([{"paket_json": json.dumps(paket, ensure_ascii=False)}])

    cikti = io.BytesIO()
    with pd.ExcelWriter(cikti, engine="openpyxl") as writer:
        islem_df.to_excel(writer, sheet_name="Mahsup_Adimlari", index=False)
        ozet_df.to_excel(writer, sheet_name="Kalan_Ozet", index=False)
        durum_df.to_excel(writer, sheet_name="Durum_Paketi", index=False)
        if duraklama_bilgisi:
            pd.DataFrame([duraklama_bilgisi]).to_excel(
                writer, sheet_name="Duraklama_Notu", index=False
            )
    return cikti.getvalue()


def checkpoint_kaydet(paket_bytes: bytes, adim: int, duraklama_bilgisi=None) -> None:
    os.makedirs(CHECKPOINT_DIR, exist_ok=True)
    tmp_path = CHECKPOINT_PATH + ".tmp"
    with open(tmp_path, "wb") as f:
        f.write(paket_bytes)
    os.replace(tmp_path, CHECKPOINT_PATH)
    st.session_state["son_paket"] = paket_bytes
    st.session_state["son_adim"] = adim
    st.session_state["duraklama_bilgisi"] = duraklama_bilgisi


def son_paketi_getir():
    if "son_paket" in st.session_state:
        return (
            st.session_state["son_paket"],
            st.session_state.get("son_adim", 0),
            st.session_state.get("duraklama_bilgisi"),
        )
    if os.path.exists(CHECKPOINT_PATH):
        with open(CHECKPOINT_PATH, "rb") as f:
            data = f.read()
        st.session_state["son_paket"] = data
        return (
            data,
            st.session_state.get("son_adim", 0),
            st.session_state.get("duraklama_bilgisi"),
        )
    return None, 0, None


def excel_paketi_yukle(uploaded_file):
    xls = pd.ExcelFile(uploaded_file)
    if "Durum_Paketi" not in xls.sheet_names:
        raise ValueError("Yüklenen Excel'de 'Durum_Paketi' sayfası bulunamadı.")
    durum_df = pd.read_excel(xls, sheet_name="Durum_Paketi")
    paket = json.loads(durum_df.loc[0, "paket_json"])

    eksikler = [
        {**x, "Tarih": date.fromisoformat(str(x["Tarih"])[:10])}
        for x in paket["eksikler"]
    ]
    fazlalar = [
        {**x, "Tarih": date.fromisoformat(str(x["Tarih"])[:10])}
        for x in paket["fazlalar"]
    ]
    ref_cache = _cache_geri_yukle(paket.get("ref_cache", {}))
    return (
        paket.get("islemler", []),
        eksikler,
        fazlalar,
        int(paket.get("adim", 0)),
        ref_cache,
        paket.get("duraklama_bilgisi"),
    )


def gib_cagrisi_sert_timeout(
    fn,
    context,
    page,
    args,
    timeout_sn,
    deneme=MAX_DENEME,
):
    """Asılı kalan GİB çağrısında beklemeyi keser; sayfa bozulursa yeniler."""
    son_hata = None
    for deneme_no in range(1, deneme + 1):
        pool = ThreadPoolExecutor(max_workers=1)
        future = pool.submit(fn, context, page, *args)
        try:
            sonuc = future.result(timeout=timeout_sn)
            pool.shutdown(wait=False)
            return sonuc
        except FuturesTimeoutError:
            son_hata = TimeoutError(
                f"GİB çağrısı {timeout_sn} sn içinde yanıt vermedi (deneme {deneme_no}/{deneme})."
            )
            pool.shutdown(wait=False, cancel_futures=True)
            try:
                page.close()
            except Exception:
                pass
            if deneme_no < deneme:
                time.sleep(1.5)
                page = _hm.gib_sayfa_ac(context)
        except Exception as e:
            son_hata = e
            pool.shutdown(wait=False, cancel_futures=True)
            if deneme_no < deneme:
                time.sleep(1.5)
                try:
                    page.close()
                except Exception:
                    pass
                page = _hm.gib_sayfa_ac(context)
    raise son_hata


yuklenen_dosya = None
raw_text = ""

if islem_tipi == "İlk İşlem":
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
else:
    yuklenen_dosya = st.file_uploader(
        "Bitmeyen işlemin Excel dosyasını yükleyin (.xlsx)",
        type=["xlsx"],
    )

buton_etiketi = "Mahsupu Başlat" if islem_tipi == "İlk İşlem" else "Kaldığı Yerden Devam Et"

if st.button(buton_etiketi, type="primary"):
    islemler = []
    eksikler = []
    fazlalar = []
    adim = 0
    ref_state = {"sorgu_sayisi": 0, "ref_cache": {}}
    duraklama_bilgisi = None
    aktif_baglam = {}
    durum_kutusu = st.empty()
    st.session_state["mahsup_tamamlandi"] = False

    try:
        if islem_tipi == "İlk İşlem":
            df = tablo_ayristir(raw_text)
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
        else:
            if yuklenen_dosya is None:
                raise ValueError("Devam işlemi için bir .xlsx dosyası yüklemelisiniz.")
            islemler, eksikler, fazlalar, adim, ref_cache, _ = excel_paketi_yukle(yuklenen_dosya)
            ref_state["ref_cache"] = ref_cache

        paket_ilk = excel_paketi_olustur(islemler, eksikler, fazlalar, adim, ref_state["ref_cache"])
        checkpoint_kaydet(paket_ilk, adim)

        tmp_dir = tempfile.mkdtemp()
        ex_idx = next((i for i, x in enumerate(eksikler) if x["Kalan"] > 0.005), len(eksikler))
        fa_idx = next((i for i, x in enumerate(fazlalar) if x["Kalan"] > 0.005), len(fazlalar))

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

            try:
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

                    if adim > 0 and adim % 10 == 0:
                        try:
                            page.close()
                        except Exception:
                            pass
                        page = _hm.gib_sayfa_ac(context)

                    siradaki_adim = adim + 1
                    ex_kalan = round(ex["Kalan"], 2)
                    fa_kalan = round(fa["Kalan"], 2)
                    fa_tarih = fa["Tarih"]
                    ex_tarih = ex["Tarih"]

                    aktif_baglam = {
                        "basarisiz_adim": siradaki_adim,
                        "son_tamamlanan_adim": adim,
                        "eksik_gb": ex["GB NO"],
                        "eksik_tarih": str(ex_tarih),
                        "eksik_kalan": ex_kalan,
                        "fazla_gb": fa["GB NO"],
                        "fazla_tarih": str(fa_tarih),
                        "fazla_kalan": fa_kalan,
                    }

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
                        aktif_baglam["asama"] = "gecikme_hesapla"
                        durum_kutusu.info(
                            f"🔄 Adım {siradaki_adim}: {ex['GB NO']} ({ex_kalan:.2f} TL) için GİB sorgulanıyor (max {gecikme_timeout} sn)..."
                        )
                        faiz_tam, page = gib_cagrisi_sert_timeout(
                            _hm.gecikme_hesapla,
                            context,
                            page,
                            (tmp_dir, ref_state, ex_kalan, ex_tarih, fa_tarih),
                            timeout_sn=gecikme_timeout,
                            deneme=max_deneme,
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
                            aktif_baglam["asama"] = "anapara_ters_cozum"
                            durum_kutusu.info(
                                f"🔄 Adım {siradaki_adim}: Ters çözüm ile ana para bulunuyor (max {ters_timeout} sn)..."
                            )
                            ana_para, faiz, page = gib_cagrisi_sert_timeout(
                                _hm.anapara_ters_cozum,
                                context,
                                page,
                                (tmp_dir, ref_state, fa_kalan, ex_tarih, fa_tarih),
                                timeout_sn=ters_timeout,
                                deneme=max_deneme,
                            )
                            fazladan_dusulen = fa_kalan
                            ex["Kalan"] = round(max(ex_kalan - ana_para, 0.0), 2)
                            fa["Kalan"] = 0.0
                            durum = "Fazla Sıfırlandı (Eksik Devam Ediyor)"
                            fa_idx += 1

                    adim = siradaki_adim
                    islemler.append({
                        "Adım": adim,
                        "Eksik GB NO": ex["GB NO"],
                        "Eksik Tarih": str(ex["Tarih"]),
                        "Fazla GB NO": fa["GB NO"],
                        "Fazla Tarih": str(fa["Tarih"]),
                        "Eksik Önceki": ex_kalan,
                        "Fazla Önceki": fa_kalan,
                        "Mahsup Ana Para": ana_para,
                        "Faiz / Zam": faiz,
                        "Fazladan Düşülen": fazladan_dusulen,
                        "Eksik Kalan": ex["Kalan"],
                        "Fazla Kalan": fa["Kalan"],
                        "Durum": durum,
                    })
                    paket_anlik = excel_paketi_olustur(
                        islemler, eksikler, fazlalar, adim, ref_state["ref_cache"]
                    )
                    checkpoint_kaydet(paket_anlik, adim, None)
            finally:
                try:
                    browser.close()
                except Exception:
                    pass

        durum_kutusu.success(
            f"✅ Mahsup tamamlandı (Toplam {adim} adım, {ref_state['sorgu_sayisi']} yeni GİB sorgusu)."
        )
        paket_bytes = excel_paketi_olustur(
            islemler, eksikler, fazlalar, adim, ref_state["ref_cache"]
        )
        checkpoint_kaydet(paket_bytes, adim, None)
        st.session_state["mahsup_tamamlandi"] = True

        ozet_df = pd.DataFrame(
            [
                {
                    "GB NO": x["GB NO"],
                    "Tip": "Eksik",
                    "Tarih": str(x["Tarih"]),
                    "İlk Tutar": x["Ilk_Tutar"],
                    "Kalan": x["Kalan"],
                }
                for x in eksikler
            ]
            + [
                {
                    "GB NO": x["GB NO"],
                    "Tip": "Fazla",
                    "Tarih": str(x["Tarih"]),
                    "İlk Tutar": x["Ilk_Tutar"],
                    "Kalan": x["Kalan"],
                }
                for x in fazlalar
            ]
        )

        st.subheader("Mahsup İşlemleri (Alt Alta)")
        st.dataframe(pd.DataFrame(islemler), use_container_width=True)

        st.subheader("Beyanname Kalan Özeti")
        st.dataframe(ozet_df, use_container_width=True)

        st.download_button(
            "Excel Olarak İndir (.xlsx)",
            data=paket_bytes,
            file_name="eksik_oncelikli_mahsup.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
        duraklama_bilgisi = {
            **aktif_baglam,
            "hata": str(e),
            "zaman": datetime.now().isoformat(timespec="seconds"),
        }
        paket_kismi = excel_paketi_olustur(
            islemler,
            eksikler,
            fazlalar,
            adim,
            ref_state["ref_cache"],
            duraklama_bilgisi=duraklama_bilgisi,
        )
        checkpoint_kaydet(paket_kismi, adim, duraklama_bilgisi)
        st.error(
            f"Adım {aktif_baglam.get('basarisiz_adim', adim + 1)} başarısız oldu, bekleme kesildi. "
            f"Son sağlam adım: {adim}. Sebep: {e}"
        )

yedek_paket, yedek_adim, yedek_not = son_paketi_getir()
if yedek_paket and not st.session_state.get("mahsup_tamamlandi", False):
    if yedek_not:
        st.warning(
            f"Başaramadığı yer: Adım {yedek_not.get('basarisiz_adim')} "
            f"({yedek_not.get('asama', 'GİB')}, Eksik: {yedek_not.get('eksik_gb')} / "
            f"Fazla: {yedek_not.get('fazla_gb')}). "
            f"Hemen devam edilebilecek paket Adım {yedek_adim}'de hazır."
        )
    st.download_button(
        f"Kaldığı Yerden Devam Dosyasını İndir (Adım {yedek_adim}.xlsx)",
        data=yedek_paket,
        file_name=f"devam_adim_{yedek_adim}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="hemen_devam_indir",
    )
