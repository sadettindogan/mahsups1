from datetime import date, datetime
import io
import json
import os
import tempfile
import time
import traceback
import pandas as pd
import streamlit as st
from playwright.sync_api import sync_playwright

import hesap_motoru as _hm

MAX_SATIR = 20
SORGULAR_ARASI_BEKLE_SN = 1.5
VARSAYILAN_DENEME = 1
RATE_LIMIT_SOGUMA_SN = 180.0
CHECKPOINT_DIR = os.path.join(tempfile.gettempdir(), "gb_mahsup_checkpoints")
CHECKPOINT_PATH = os.path.join(CHECKPOINT_DIR, "son_paket.xlsx")

st.set_page_config(page_title="Eksik Öncelikli Mahsup Motoru", layout="wide")
st.title("Eksik Öncelikli GB Mahsup Motoru")

st.warning(
    "Uyarı: eksik ödeme önünde - işareti olacak şekilde, fazla ödemeye işaret olmadan girilmeli. "
    "Tutar verisi nokta (.) olmadan ondalık virgülle ve iki ondalık olacak şekilde girilmelidir. "
    f"Tek seferde en fazla {MAX_SATIR} satır önerilir; her adımdan sonra devam onayı istenir, "
    "takılma veya hata olursa kısmi Excel çıktısı (Duraklama_Notu dahil) üretilir."
)

islem_tipi = st.radio(
    "İşlem Türü",
    ["İlk İşlem", "Devam İşlemi"],
    horizontal=True,
)

with st.expander("Sorgu ve Bekleme Ayarları"):
    deneme_sayisi = int(
        st.number_input(
            "Adım başına maksimum deneme",
            min_value=1,
            max_value=3,
            value=VARSAYILAN_DENEME,
            step=1,
        )
    )
    sorgu_arasi_bekle = float(
        st.number_input(
            "Sorgular arası bekleme (sn)",
            min_value=0.0,
            max_value=10.0,
            value=SORGULAR_ARASI_BEKLE_SN,
            step=0.5,
        )
    )


def _rate_limit_mi(exc: Exception) -> bool:
    if isinstance(exc, _hm.GibRateLimitError) or type(exc).__name__ == "GibRateLimitError":
        return True
    msg = str(exc).lower()
    return any(
        k in msg
        for k in (
            "rate limit",
            "servis istek limiti",
            "istek limiti",
            "daha sonra deneyiniz",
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
                key = tuple(
                    _cache_geri_yukle(x) for x in json.loads(k[len("__tuple__:") :])
                )
            else:
                key = k
            out[key] = _cache_geri_yukle(v)
        return out
    if isinstance(obj, list):
        return [_cache_geri_yukle(x) for x in obj]
    return obj


def _onbellekli_gecikme_sarmala(ref_state: dict):
    sonuc_cache = ref_state.setdefault("sonuc_cache", {})
    orijinal_fn = _hm.gecikme_hesapla

    def _sarmali_gecikme(*args, **kwargs):
        if len(args) == 7:
            context, page, tmp_dir, r_state, ana_para, vade, odeme = args
            key = (
                f"{float(ana_para):.2f}|"
                f"{_hm.tarih_str(vade)}|{_hm.tarih_str(odeme)}"
            )
            if key in sonuc_cache:
                return round(float(sonuc_cache[key]), 2), page
            zam, yeni_page = orijinal_fn(*args, **kwargs)
            sonuc_cache[key] = round(float(zam), 2)
            r_state["sonuc_cache"] = sonuc_cache
            return zam, yeni_page
        return orijinal_fn(*args, **kwargs)

    return _sarmali_gecikme


def excel_paketi_olustur(
    islemler,
    eksikler,
    fazlalar,
    adim,
    ref_cache,
    sonuc_cache=None,
    duraklama_notu=None,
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
        "sonuc_cache": _json_icin_temizle(sonuc_cache or {}),
        "islemler": _json_icin_temizle(islemler),
        "eksikler": [{**x, "Tarih": str(x["Tarih"])} for x in eksikler],
        "fazlalar": [{**x, "Tarih": str(x["Tarih"])} for x in fazlalar],
        "duraklama_notu": duraklama_notu,
    }
    durum_df = pd.DataFrame([{"paket_json": json.dumps(paket, ensure_ascii=False)}])

    cikti = io.BytesIO()
    with pd.ExcelWriter(cikti, engine="openpyxl") as writer:
        islem_df.to_excel(writer, sheet_name="Mahsup_Adimlari", index=False)
        ozet_df.to_excel(writer, sheet_name="Kalan_Ozet", index=False)
        durum_df.to_excel(writer, sheet_name="Durum_Paketi", index=False)
        if duraklama_notu:
            pd.DataFrame([duraklama_notu]).to_excel(
                writer, sheet_name="Duraklama_Notu", index=False
            )
    return cikti.getvalue()


def checkpoint_kaydet(paket_bytes: bytes, adim: int, duraklama_notu=None) -> None:
    os.makedirs(CHECKPOINT_DIR, exist_ok=True)
    tmp_path = CHECKPOINT_PATH + ".tmp"
    with open(tmp_path, "wb") as f:
        f.write(paket_bytes)
    os.replace(tmp_path, CHECKPOINT_PATH)
    st.session_state["son_paket"] = paket_bytes
    st.session_state["son_adim"] = adim
    st.session_state["son_duraklama_notu"] = duraklama_notu


def son_paketi_getir():
    if "son_paket" in st.session_state:
        return (
            st.session_state["son_paket"],
            st.session_state.get("son_adim", 0),
            st.session_state.get("son_duraklama_notu"),
        )
    if os.path.exists(CHECKPOINT_PATH):
        with open(CHECKPOINT_PATH, "rb") as f:
            data = f.read()
        st.session_state["son_paket"] = data
        return (
            data,
            st.session_state.get("son_adim", 0),
            st.session_state.get("son_duraklama_notu"),
        )
    return None, 0, None


def excel_paketi_yukle_kaynaktan(kaynak):
    xls = pd.ExcelFile(kaynak)
    if "Durum_Paketi" not in xls.sheet_names:
        raise ValueError("Excel'de 'Durum_Paketi' sayfası bulunamadı.")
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
    sonuc_cache = _cache_geri_yukle(paket.get("sonuc_cache", {}))
    return (
        paket.get("islemler", []),
        eksikler,
        fazlalar,
        int(paket.get("adim", 0)),
        ref_cache,
        sonuc_cache,
    )


def log_yaz(satirlar: list[str], kutu, mesaj: str) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    satir = f"[{ts}] {mesaj}"
    satirlar.append(satir)
    print(satir, flush=True)
    kutu.code("\n".join(satirlar[-25:]), language="text")


def gib_cagrisi_guvenli(
    fn,
    context,
    page,
    *args,
    deneme=VARSAYILAN_DENEME,
    bekleme=3.0,
    nefes_sn=SORGULAR_ARASI_BEKLE_SN,
    log_fn=None,
):
    son_hata = None
    for deneme_no in range(1, deneme + 1):
        t0 = time.monotonic()
        try:
            if log_fn:
                log_fn(f"{fn.__name__} başladı (deneme {deneme_no}/{deneme})")
            sonuc = fn(context, page, *args)
            sure = round(time.monotonic() - t0, 1)
            if log_fn:
                log_fn(f"{fn.__name__} bitti ({sure} sn)")
            if nefes_sn > 0:
                time.sleep(nefes_sn)
            return sonuc, sure, deneme_no
        except Exception as e:
            son_hata = e
            sure = round(time.monotonic() - t0, 1)
            if log_fn:
                log_fn(f"{fn.__name__} HATA ({sure} sn): {type(e).__name__}: {e}")
            if _rate_limit_mi(e) or deneme_no == deneme:
                break
            time.sleep(bekleme * deneme_no)
            try:
                page.close()
            except Exception:
                pass
            page = _hm.gib_sayfa_ac(context)
    raise son_hata


def tek_adim_calistir(kaynak_tipi: str, raw_text: str, yuklenen_dosya):
    islemler = []
    eksikler = []
    fazlalar = []
    adim = 0
    ref_state = {"sorgu_sayisi": 0, "ref_cache": {}, "sonuc_cache": {}}
    aktif_baglam = {}
    durum_kutusu = st.empty()
    log_satirlari = list(st.session_state.get("canli_log", []))
    log_kutusu = st.empty()
    log_kutusu.code("\n".join(log_satirlari[-25:]), language="text")

    st.session_state["mahsup_tamamlandi"] = False
    st.session_state["onay_bekleniyor"] = False

    def _log(msg: str):
        log_yaz(log_satirlari, log_kutusu, msg)
        st.session_state["canli_log"] = log_satirlari

    try:
        _log("Girdi ayrıştırılıyor...")
        if kaynak_tipi == "ilk":
            df = tablo_ayristir(raw_text)
            if len(df) > MAX_SATIR:
                _log(f"Uyarı: {len(df)} satır girildi (önerilen sınır {MAX_SATIR}).")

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
        elif kaynak_tipi == "yuklenen":
            if yuklenen_dosya is None:
                raise ValueError("Devam işlemi için bir .xlsx dosyası yüklemelisiniz.")
            islemler, eksikler, fazlalar, adim, ref_cache, sonuc_cache = (
                excel_paketi_yukle_kaynaktan(yuklenen_dosya)
            )
            ref_state["ref_cache"] = ref_cache
            ref_state["sonuc_cache"] = sonuc_cache
        else:
            yedek_bytes, _, _ = son_paketi_getir()
            if not yedek_bytes:
                raise ValueError("Sonraki adım için kayıtlı paket bulunamadı.")
            islemler, eksikler, fazlalar, adim, ref_cache, sonuc_cache = (
                excel_paketi_yukle_kaynaktan(io.BytesIO(yedek_bytes))
            )
            ref_state["ref_cache"] = ref_cache
            ref_state["sonuc_cache"] = sonuc_cache

        _log(
            f"Eksik: {len(eksikler)}, Fazla: {len(fazlalar)}, "
            f"Mevcut adım: {adim}, Mod: Tek Adım + Onay"
        )

        if not eksikler:
            st.warning("Listede mahsup edilecek 'Eksik' (-) satır bulunamadı.")
            return
        if not fazlalar:
            st.warning("Listede mahsup yapacak 'Fazla' (işaretsiz pozitif) satır bulunamadı.")
            return

        ex_idx = next(
            (i for i, x in enumerate(eksikler) if x["Kalan"] > 0.005), len(eksikler)
        )
        fa_idx = next(
            (i for i, x in enumerate(fazlalar) if x["Kalan"] > 0.005), len(fazlalar)
        )

        if ex_idx >= len(eksikler) or fa_idx >= len(fazlalar):
            paket_son = excel_paketi_olustur(
                islemler,
                eksikler,
                fazlalar,
                adim,
                ref_state["ref_cache"],
                ref_state["sonuc_cache"],
                None,
            )
            checkpoint_kaydet(paket_son, adim, None)
            st.session_state["mahsup_tamamlandi"] = True
            durum_kutusu.success(f"✅ Tüm mahsup adımları tamamlandı (Toplam {adim} adım).")
            return

        ex = eksikler[ex_idx]
        fa = fazlalar[fa_idx]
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
            elif ex["Kalan"] <= 0.005:
                ex["Kalan"] = 0.0
                durum = "Eksik Sıfırlandı (GİB Sorgusu Yok)"
            else:
                fa["Kalan"] = 0.0
                durum = "Fazla Sıfırlandı — Eksik Devam Ediyor (GİB Sorgusu Yok)"
        else:
            tmp_dir = tempfile.mkdtemp()
            gecikme_fn = _onbellekli_gecikme_sarmala(ref_state)

            chromium_path = _hm.chromium_yolu_bul()
            _log(f"Chromium yolu: {chromium_path or 'varsayılan'}")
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
                _log("Tarayıcı başlatılıyor...")
                browser = p.chromium.launch(**launch_kwargs)
                context = browser.new_context(accept_downloads=True)
                _log("GİB sayfası açılıyor...")
                page = _hm.gib_sayfa_ac(context)
                _log("GİB sayfası açıldı.")

                try:
                    aktif_baglam["asama"] = "gecikme_hesapla"
                    durum_kutusu.info(
                        f"🔄 Adım {siradaki_adim}: {ex['GB NO']} ({ex_kalan:.2f} TL) "
                        f"için GİB gecikme zammı sorgulanıyor..."
                    )
                    (faiz_tam, page), sure_sn, deneme_no = gib_cagrisi_guvenli(
                        gecikme_fn,
                        context,
                        page,
                        tmp_dir,
                        ref_state,
                        ex_kalan,
                        ex_tarih,
                        fa_tarih,
                        deneme=deneme_sayisi,
                        nefes_sn=sorgu_arasi_bekle,
                        log_fn=_log,
                    )
                    aktif_baglam["son_sure_sn"] = sure_sn
                    aktif_baglam["son_deneme_no"] = deneme_no
                    toplam_ihtiyac = round(ex_kalan + faiz_tam, 2)

                    if toplam_ihtiyac <= fa_kalan:
                        ana_para = ex_kalan
                        faiz = faiz_tam
                        fazladan_dusulen = toplam_ihtiyac
                        ex["Kalan"] = 0.0
                        fa["Kalan"] = round(fa_kalan - toplam_ihtiyac, 2)
                        durum = "Eksik Sıfırlandı (Tam Karşılama)"
                    else:
                        aktif_baglam["asama"] = "anapara_ters_cozum"
                        durum_kutusu.info(
                            f"🔄 Adım {siradaki_adim}: Fazla yetersiz ({fa_kalan:.2f} TL). "
                            f"Ters çözüm ile ana para bulunuyor..."
                        )
                        (ana_para, faiz, page), sure_sn, deneme_no = (
                            gib_cagrisi_guvenli(
                                _hm.anapara_ters_cozum,
                                context,
                                page,
                                tmp_dir,
                                ref_state,
                                fa_kalan,
                                ex_tarih,
                                fa_tarih,
                                deneme=deneme_sayisi,
                                nefes_sn=sorgu_arasi_bekle,
                                log_fn=_log,
                            )
                        )
                        aktif_baglam["son_sure_sn"] = sure_sn
                        aktif_baglam["son_deneme_no"] = deneme_no
                        fazladan_dusulen = fa_kalan
                        ex["Kalan"] = round(max(ex_kalan - ana_para, 0.0), 2)
                        fa["Kalan"] = 0.0
                        durum = "Fazla Sıfırlandı (Eksik Devam Ediyor)"
                finally:
                    try:
                        browser.close()
                    except Exception:
                        pass

        adim = siradaki_adim
        islemler.append(
            {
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
            }
        )

        paket_bytes = excel_paketi_olustur(
            islemler,
            eksikler,
            fazlalar,
            adim,
            ref_state["ref_cache"],
            ref_state["sonuc_cache"],
            None,
        )
        checkpoint_kaydet(paket_bytes, adim, None)
        _log(f"Adım {adim} tamamlandı ve kaydedildi.")

        kalan_eksik_var = any(x["Kalan"] > 0.005 for x in eksikler)
        kalan_fazla_var = any(x["Kalan"] > 0.005 for x in fazlalar)
        if kalan_eksik_var and kalan_fazla_var:
            st.session_state["onay_bekleniyor"] = True
            durum_kutusu.info(
                f"⏸️ Adım {adim} tamamlandı. Sonraki adıma geçmek için aşağıdan onay verin."
            )
        else:
            st.session_state["mahsup_tamamlandi"] = True
            durum_kutusu.success(f"✅ Mahsup tamamlandı (Toplam {adim} adım).")
    except Exception as e:
        tb_text = traceback.format_exc()
        _log(f"KRİTİK HATA: {type(e).__name__}: {e}")
        duraklama_notu = {
            **aktif_baglam,
            "hata": f"{type(e).__name__}: {e}",
            "traceback": tb_text[-1500:],
            "zaman": datetime.now().isoformat(timespec="seconds"),
        }
        if _rate_limit_mi(e):
            st.session_state["rate_limit_until"] = time.monotonic() + RATE_LIMIT_SOGUMA_SN
            duraklama_notu["sebep"] = "GİB_RATE_LIMIT"
            duraklama_notu["onerilen_bekleme_sn"] = RATE_LIMIT_SOGUMA_SN

        paket_kismi = excel_paketi_olustur(
            islemler,
            eksikler,
            fazlalar,
            adim,
            ref_state["ref_cache"],
            ref_state["sonuc_cache"],
            duraklama_notu=duraklama_notu,
        )
        checkpoint_kaydet(paket_kismi, adim, duraklama_notu)

        hata_mesaji = (
            f"Hata (Adım {aktif_baglam.get('basarisiz_adim', adim + 1)}, "
            f"son sağlam: {adim}): {type(e).__name__}: {e}"
        )
        st.session_state["son_hata"] = hata_mesaji
        st.error(hata_mesaji)
        with st.expander("Hata Detayı (Traceback)", expanded=True):
            st.code(tb_text, language="text")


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

kalan_soguma = max(
    0.0, st.session_state.get("rate_limit_until", 0.0) - time.monotonic()
)
if kalan_soguma > 0:
    st.error(
        f"GİB servis istek limiti aktif. Yeni deneme için yaklaşık {int(kalan_soguma)} sn bekleyin."
    )

buton_etiketi = (
    "İlk Adımı Başlat" if islem_tipi == "İlk İşlem" else "Yüklenen Dosyadan 1 Adım İlerle"
)

if st.button(buton_etiketi, type="primary"):
    st.session_state["canli_log"] = []
    kaynak_tipi = "ilk" if islem_tipi == "İlk İşlem" else "yuklenen"
    tek_adim_calistir(kaynak_tipi, raw_text, yuklenen_dosya)

yedek_paket, yedek_adim, yedek_not = son_paketi_getir()

if st.session_state.get("onay_bekleniyor", False) and yedek_paket:
    st.divider()
    st.subheader(f"Adım {yedek_adim} tamamlandı — Devam etmek istiyor musunuz?")
    col_evet, col_hayir = st.columns(2)
    with col_evet:
        if st.button("Evet, Sonraki Adıma Geç", type="primary", key="onay_evet"):
            tek_adim_calistir("checkpoint", "", None)
            yedek_paket, yedek_adim, yedek_not = son_paketi_getir()
    with col_hayir:
        if st.button("Hayır, Burada Dur", key="onay_hayir"):
            st.session_state["onay_bekleniyor"] = False
            st.session_state["mahsup_tamamlandi"] = True
            st.info(f"İşlem Adım {yedek_adim} seviyesinde durduruldu.")

if yedek_paket:
    try:
        islemler_g, eksikler_g, fazlalar_g, adim_g, _, _ = (
            excel_paketi_yukle_kaynaktan(io.BytesIO(yedek_paket))
        )
        if islemler_g:
            st.subheader("Mahsup İşlemleri (Alt Alta)")
            st.dataframe(pd.DataFrame(islemler_g), use_container_width=True)
        ozet_rows = [
            {
                "GB NO": x["GB NO"],
                "Tip": "Eksik",
                "Tarih": str(x["Tarih"]),
                "İlk Tutar": x["Ilk_Tutar"],
                "Kalan": x["Kalan"],
            }
            for x in eksikler_g
        ] + [
            {
                "GB
