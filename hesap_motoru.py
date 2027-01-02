import math
import os
import re
import subprocess
import sys
import tempfile
import time
from datetime import date
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

GIB_URL = "https://dijital.gib.gov.tr/hesaplamalar/GecikmeZamVeFaizHesaplama"
TARIH_TAM_PATTERN = re.compile(r"^(\d{1,2})[./](\d{1,2})[./](\d{4})$")
PDF_BUTTON_TIMEOUT_MS = int(os.environ.get("GIB_PDF_TIMEOUT_MS", "35000"))

RATE_LIMIT_IFADELERI = (
    "servis istek limiti",
    "istek limiti",
    "çok fazla istek",
    "too many requests",
    "daha sonra deneyiniz",
    "captcha",
    "engell",
)

_VARSAYILAN_STATE = {"sorgu_sayisi": 0, "ref_cache": {}}


class GibRateLimitError(RuntimeError):
    """GİB servis istek limiti aşıldığında fırlatılır."""


def chromium_yolu_bul():
    homes = []
    if sys.platform == "win32":
        homes = [
            os.path.expanduser(r"~\AppData\Local\ms-playwright"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "ms-playwright"),
        ]
    elif sys.platform == "darwin":
        homes = [os.path.expanduser("~/Library/Caches/ms-playwright")]
    else:
        homes = [os.path.expanduser("~/.cache/ms-playwright")]

    for home in homes:
        if not os.path.isdir(home):
            continue
        for root, _, files in os.walk(home):
            for f in files:
                if f in ("chrome", "chrome.exe", "chromium", "chromium.exe"):
                    return os.path.join(root, f)

    for candidate in ("chromium-browser", "chromium", "google-chrome", "chrome"):
        cmd = ["where", candidate] if sys.platform == "win32" else ["which", candidate]
        try:
            path = subprocess.run(cmd, capture_output=True, text=True).stdout.strip()
        except Exception:
            path = ""
        if path and os.path.isfile(path):
            return path

    for fixed in (
        "/usr/bin/chromium",
        "/usr/bin/chromium-browser",
        "/usr/bin/google-chrome",
        "/snap/bin/chromium",
    ):
        if os.path.isfile(fixed):
            return fixed
    return None


def tarih_str(t) -> str:
    if hasattr(t, "strftime"):
        return t.strftime("%d.%m.%Y")
    m = TARIH_TAM_PATTERN.match(str(t).strip())
    if m:
        return f"{m.group(1).zfill(2)}.{m.group(2).zfill(2)}.{m.group(3)}"
    return str(t).strip()


def miktar_tr_str(deger) -> str:
    if isinstance(deger, float):
        return f"{deger:.2f}".replace(".", ",")
    if isinstance(deger, int):
        return str(deger)
    s = str(deger).strip()
    if "." in s and "," not in s:
        return s.replace(".", ",")
    return s


def parse_gib_sayi(val) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("TL", "").replace("₺", "").replace("\xa0", "").replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    return float(s)


def gib_sayfa_ac(context, eski_page=None):
    if eski_page is not None:
        try:
            eski_page.close()
        except Exception:
            pass
    page = context.new_page()
    page.set_default_timeout(25000)
    page.goto(GIB_URL, wait_until="domcontentloaded", timeout=45000)
    try:
        page.wait_for_load_state("networkidle", timeout=20000)
    except Exception:
        pass
    page.wait_for_selector("input[id^='odenecekMiktar']", state="visible", timeout=25000)
    time.sleep(0.5)
    return page


def _miktar_inputlari(page):
    return page.query_selector_all("input[id^='odenecekMiktar']")


def _satir_sayisi(page) -> int:
    return len(_miktar_inputlari(page))


def _yeni_satir_ekle(page) -> bool:
    once = _satir_sayisi(page)
    for _ in range(5):
        btn = page.query_selector("button[aria-label='add']")
        if not btn:
            time.sleep(0.5)
            continue
        btn.scroll_into_view_if_needed()
        btn.click()
        deadline = time.time() + 5
        while time.time() < deadline:
            if _satir_sayisi(page) > once:
                return True
            time.sleep(0.2)
    return False


def _dropdown_sec(page, form_index: int):
    dropdown_id = f"gecikmeTipi{form_index}"
    mevcut = page.query_selector(f"input[name='{dropdown_id}']")
    if mevcut:
        mevcut_deger = (mevcut.get_attribute("value") or "").lower()
        if "gecikme" in mevcut_deger or "zam" in mevcut_deger:
            return
    dropdown_div = page.query_selector(f"#{dropdown_id}")
    if not dropdown_div:
        return
    dropdown_div.scroll_into_view_if_needed()
    dropdown_div.click()
    time.sleep(0.35)
    page.wait_for_selector("ul[role='listbox']", timeout=8000)
    gecikme_li = (
        page.query_selector("li[data-value='Gecikme Zammı']")
        or page.query_selector("li:has-text('Gecikme Zammı')")
    )
    if gecikme_li:
        gecikme_li.click()
    else:
        page.keyboard.press("Escape")


def _formu_sifirla(page):
    reset_btn = page.query_selector("#reset")
    if reset_btn and reset_btn.is_visible():
        reset_btn.click()
        page.wait_for_selector("input[id^='odenecekMiktar']", timeout=15000)
        time.sleep(0.35)


def _sayfa_uyari_kontrol(page):
    seciciler = [
        "[role='alert']",
        ".MuiAlert-message",
        ".MuiSnackbarContent-message",
        ".ant-message-notice-content",
    ]
    bulunanlar = []
    for sel in seciciler:
        try:
            for el in page.locator(sel).all():
                if el.is_visible():
                    metin = " ".join((el.inner_text() or "").split()).strip()
                    if metin and metin not in bulunanlar:
                        bulunanlar.append(metin[:300])
        except Exception:
            pass
    return " | ".join(bulunanlar) if bulunanlar else None


def _pdf_butonunu_bekle(page, timeout_ms: int = PDF_BUTTON_TIMEOUT_MS):
    deadline = time.monotonic() + (timeout_ms / 1000.0)
    son_uyari = None
    while time.monotonic() < deadline:
        uyari = _sayfa_uyari_kontrol(page)
        if uyari:
            son_uyari = uyari
            low = uyari.lower()
            if any(k in low for k in RATE_LIMIT_IFADELERI):
                raise GibRateLimitError(f"GİB rate limit: {uyari}")
        btn = page.query_selector("#exportPdfButton")
        if btn:
            try:
                if btn.is_visible() and btn.is_enabled():
                    return
            except Exception:
                pass
        time.sleep(0.4)
    ek_not = f" (Son uyarı: {son_uyari})" if son_uyari else ""
    raise RuntimeError(
        f"[BEKLEME] #exportPdfButton aktif olmadı ({timeout_ms}ms){ek_not}"
    )


def _excel_zam_oku(excel_yolu: str, adet: int) -> list[float]:
    wb = load_workbook(excel_yolu, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise RuntimeError("[EXCEL] İndirilen Excel boş.")

    header_idx = None
    zam_col = None
    for r_i, row in enumerate(rows[:8]):
        for c_i, val in enumerate(row):
            txt = str(val or "").lower()
            if "gecikme" in txt or "zam" in txt or "faiz" in txt:
                header_idx = r_i
                zam_col = c_i
                break
        if header_idx is not None:
            break

    if header_idx is not None and zam_col is not None:
        sonuclar = []
        for i in range(adet):
            satir = rows[header_idx + 1 + i]
            sonuclar.append(round(parse_gib_sayi(satir[zam_col]), 2))
        return sonuclar

    # GİB klasik şablon fallback (G3, G4...)
    sonuclar = []
    for i in range(adet):
        sonuclar.append(round(parse_gib_sayi(ws[f"G{3 + i}"].value), 2))
    return sonuclar


def gib_grup_sorgu(
    page,
    tmp_dir: str,
    kalemler: list[tuple[float, date, date]],
    etiket: str = "grup",
    reset_yap: bool = True,
):
    if reset_yap:
        _formu_sifirla(page)

    for idx, (miktar, vade, odeme) in enumerate(kalemler):
        inputs = _miktar_inputlari(page)
        if not inputs:
            raise RuntimeError("[FORM] Miktar alanı bulunamadı.")
        inp_miktar = inputs[-1] if idx > 0 else inputs[0]
        inp_id = inp_miktar.get_attribute("id") or ""
        m_idx = re.search(r"(\d+)$", inp_id)
        form_index = int(m_idx.group(1)) if m_idx else (idx + 1)

        if idx == 0:
            _dropdown_sec(page, form_index)

        inp_miktar.click()
        inp_miktar.fill("")
        inp_miktar.fill(miktar_tr_str(miktar))

        inp_vade = page.locator(f"#vadeTarihi{form_index}, input[id^='vadeTarihi']").nth(
            0 if idx == 0 else -1
        )
        inp_vade.click()
        inp_vade.fill("")
        inp_vade.fill(tarih_str(vade))
        page.keyboard.press("Escape")

        inp_odeme = page.locator(f"#odemeTarihi{form_index}, input[id^='odemeTarihi']").nth(
            0 if idx == 0 else -1
        )
        inp_odeme.click()
        inp_odeme.fill("")
        inp_odeme.fill(tarih_str(odeme))
        page.keyboard.press("Escape")

        if idx < len(kalemler) - 1:
            if not _yeni_satir_ekle(page):
                raise RuntimeError("[FORM] GİB formunda yeni satır eklenemedi.")

    page.wait_for_selector("#submit:enabled", timeout=15000)
    page.click("#submit")
    _pdf_butonunu_bekle(page, PDF_BUTTON_TIMEOUT_MS)
    time.sleep(0.5)

    stamp = int(time.time() * 1000)
    excel_yolu = os.path.join(tmp_dir, f"{etiket}_{stamp}.xlsx")
    try:
        with page.expect_download(timeout=60000) as xl_info:
            page.get_by_text("Excel'e Aktar").click()
        xl_info.value.save_as(excel_yolu)
        return _excel_zam_oku(excel_yolu, len(kalemler))
    except GibRateLimitError:
        raise
    except Exception as e:
        raise RuntimeError(f"[EXCEL_AKTAR] {type(e).__name__}: {e}") from e
    finally:
        if os.path.exists(excel_yolu):
            try:
                os.remove(excel_yolu)
            except Exception:
                pass


def gib_sorgu_kurtarmali(context, page, tmp_dir, kalemler, etiket, ilk_mi=False):
    son_hata = None
    for deneme in range(2):
        try:
            res = gib_grup_sorgu(
                page,
                tmp_dir,
                kalemler,
                etiket=etiket,
                reset_yap=not (ilk_mi and deneme == 0),
            )
            return res, page, None
        except GibRateLimitError:
            raise
        except Exception as e:
            son_hata = f"{type(e).__name__}: {e}"
            if any(k in son_hata.lower() for k in RATE_LIMIT_IFADELERI):
                raise GibRateLimitError(son_hata) from e
            try:
                page = gib_sayfa_ac(context, page)
            except Exception as e2:
                son_hata = f"{son_hata} | sayfa_ac: {type(e2).__name__}: {e2}"
    return [0.0] * len(kalemler), page, son_hata


def _playwright_baslat():
    p = sync_playwright().start()
    launch_kwargs = dict(
        headless=True,
        args=[
            "--no-sandbox",
            "--disable-dev-shm-usage",
            "--disable-blink-features=AutomationControlled",
        ],
    )
    exe_path = chromium_yolu_bul()
    if exe_path:
        launch_kwargs["executable_path"] = exe_path
    browser = p.chromium.launch(**launch_kwargs)
    context = browser.new_context(accept_downloads=True)
    page = gib_sayfa_ac(context)
    return p, browser, context, page


def gecikme_hesapla(*args, **kwargs):
    if len(args) == 7:
        context, page, tmp_dir, ref_state, ana_para, vade, odeme = args
        ilk_mi = ref_state["sorgu_sayisi"] == 0
        try:
            sonuclar, page, err = gib_sorgu_kurtarmali(
                context,
                page,
                tmp_dir,
                [(ana_para, vade, odeme)],
                f"gz_{ref_state['sorgu_sayisi']}",
                ilk_mi=ilk_mi,
            )
        except GibRateLimitError:
            ref_state["sorgu_sayisi"] += 1
            raise
        ref_state["sorgu_sayisi"] += 1
        if err is not None:
            raise RuntimeError(f"GİB gecikme zammı sorgusu başarısız: {err}")
        return round(sonuclar[0], 2), page

    if len(args) == 3:
        ana_para, vade, odeme = args
        tmp_dir = tempfile.mkdtemp()
        p, browser, context, page = _playwright_baslat()
        try:
            zam, _ = gecikme_hesapla(
                context, page, tmp_dir, _VARSAYILAN_STATE, ana_para, vade, odeme
            )
            return zam
        finally:
            try:
                browser.close()
                p.stop()
            except Exception:
                pass

    raise TypeError("gecikme_hesapla beklenen argümanlarla çağrılmadı.")


def anapara_ters_cozum(*args, **kwargs):
    if len(args) in (7, 8):
        context, page, tmp_dir, ref_state, hedef_toplam, vade, odeme = args[:7]
        max_eksik = args[7] if len(args) == 8 else float(kwargs.get("max_eksik", 1.0))

        vade_s, odeme_s = tarih_str(vade), tarih_str(odeme)
        ref_key = (vade_s, odeme_s)
        ref_miktar = 1000.0

        if ref_key in ref_state["ref_cache"]:
            ref_zam = ref_state["ref_cache"][ref_key]
        else:
            ilk_mi = ref_state["sorgu_sayisi"] == 0
            try:
                res, page, ref_err = gib_sorgu_kurtarmali(
                    context,
                    page,
                    tmp_dir,
                    [(ref_miktar, vade, odeme)],
                    "ref",
                    ilk_mi=ilk_mi,
                )
            except GibRateLimitError:
                ref_state["sorgu_sayisi"] += 1
                raise
            ref_state["sorgu_sayisi"] += 1
            if ref_err is not None:
                raise RuntimeError(f"GİB referans sorgusu başarısız: {ref_err}")
            ref_zam = res[0]
            ref_state["ref_cache"][ref_key] = ref_zam

        ref_toplam = ref_miktar + ref_zam
        if ref_toplam <= 0:
            return round(hedef_toplam, 2), 0.0, page

        tahmin = math.floor(((hedef_toplam * ref_miktar) / ref_toplam) * 100) / 100
        alt_sinir = hedef_toplam - max_eksik
        en_iyi = None

        for adim in range(1, 7):
            ilk_mi = ref_state["sorgu_sayisi"] == 0
            try:
                res, page, err = gib_sorgu_kurtarmali(
                    context,
                    page,
                    tmp_dir,
                    [(tahmin, vade, odeme)],
                    f"ap_{adim}",
                    ilk_mi=ilk_mi,
                )
            except GibRateLimitError:
                ref_state["sorgu_sayisi"] += 1
                raise
            ref_state["sorgu_sayisi"] += 1
            if err is not None:
                continue

            zam = res[0]
            toplam = round(tahmin + zam, 2)
            if toplam <= hedef_toplam and (en_iyi is None or toplam > en_iyi[2]):
                en_iyi = (tahmin, zam, toplam)
            if alt_sinir <= toplam <= hedef_toplam:
                en_iyi = (tahmin, zam, toplam)
                break

            fark = hedef_toplam - toplam
            duzeltme = (fark / ref_toplam) * ref_miktar
            if abs(duzeltme) < 0.01:
                duzeltme = -0.01 if toplam > hedef_toplam else 0.01
            tahmin = max(0.0, round(tahmin + duzeltme, 2))

        if en_iyi is None:
            return round(tahmin, 2), 0.0, page
        return round(en_iyi[0], 2), round(en_iyi[1], 2), page

    if len(args) in (3, 4):
        hedef_toplam, vade, odeme = args[:3]
        max_eksik = args[3] if len(args) == 4 else float(kwargs.get("max_eksik", 1.0))
        tmp_dir = tempfile.mkdtemp()
        p, browser, context, page = _playwright_baslat()
        try:
            ana_para, zam, _ = anapara_ters_cozum(
                context, page, tmp_dir, _VARSAYILAN_STATE, hedef_toplam, vade, odeme, max_eksik
            )
            return ana_para, zam
        finally:
            try:
                browser.close()
                p.stop()
            except Exception:
                pass

    raise TypeError("anapara_ters_cozum beklenen argümanlarla çağrılmadı.")
