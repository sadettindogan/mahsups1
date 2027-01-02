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
PDF_BUTTON_TIMEOUT_MS = int(os.environ.get("GIB_PDF_TIMEOUT_MS", "20000"))

RATE_LIMIT_IFADELERI = (
    "servis istek limiti",
    "istek limiti",
    "çok fazla istek",
    "too many requests",
    "daha sonra deneyiniz",
    "hata",
    "bulunamadı",
    "geçersiz",
    "oturum",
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
    s = str(val).strip().replace(" ", "")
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
    page.set_default_timeout(20000)
    page.goto(GIB_URL, wait_until="domcontentloaded", timeout=30000)
    try:
        page.wait_for_load_state("networkidle", timeout=12000)
    except Exception:
        pass
    page.wait_for_selector("#odenecekMiktar1", state="visible", timeout=20000)
    time.sleep(0.4)
    return page


def _satir_sayisi(page) -> int:
    return len(page.query_selector_all("input[id^='odenecekMiktar']"))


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
        mevcut_deger = mevcut.get_attribute("value") or ""
        if "Gecikme Zammı" in mevcut_deger or "gecikmezammi" in mevcut_deger.lower():
            return
    dropdown_div = page.wait_for_selector(f"#{dropdown_id}", timeout=8000)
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
        page.wait_for_selector("#odenecekMiktar1", timeout=15000)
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


def _hata_kaniti_kaydet(page, tmp_dir: str, etiket: str):
    try:
        os.makedirs(tmp_dir, exist_ok=True)
        stamp = int(time.time() * 1000)
        png_path = os.path.join(tmp_dir, f"hata_{etiket}_{stamp}.png")
        html_path = os.path.join(tmp_dir, f"hata_{etiket}_{stamp}.html")
        page.screenshot(path=png_path, full_page=True)
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(page.content())
    except Exception:
        pass


def _pdf_butonunu_bekle(page, timeout_ms: int = PDF_BUTTON_TIMEOUT_MS):
    deadline = time.monotonic() + (timeout_ms / 1000.0)
    son_uyari = None
    while time.monotonic() < deadline:
        uyari = _sayfa_uyari_kontrol(page)
        if uyari:
            son_uyari = uyari
            low = uyari.lower()
            if "servis istek limiti" in low or "istek limiti" in low:
                raise GibRateLimitError(f"GİB rate limit: {uyari}")
            if any(k in low for k in RATE_LIMIT_IFADELERI):
                raise RuntimeError(f"GİB sayfa uyarısı: {uyari}")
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
        f"Timeout {timeout_ms}ms exceeded waiting for #exportPdfButton:enabled{ek_not}"
    )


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
        form_index = _satir_sayisi(page)
        if idx == 0:
            _dropdown_sec(page, form_index)

        inp_miktar = page.wait_for_selector(f"#odenecekMiktar{form_index}", timeout=15000)
        inp_miktar.click()
        inp_miktar.fill("")
        inp_miktar.fill(miktar_tr_str(miktar))

        inp_vade = page.wait_for_selector(f"#vadeTarihi{form_index}", timeout=15000)
        inp_vade.click()
        inp_vade.fill("")
        inp_vade.fill(tarih_str(vade))
        page.keyboard.press("Escape")

        inp_odeme = page.wait_for_selector(f"#odemeTarihi{form_index}", timeout=15000)
        inp_odeme.click()
        inp_odeme.fill("")
        inp_odeme.fill(tarih_str(odeme))
        page.keyboard.press("Escape")

        if idx < len(kalemler) - 1:
            if not _yeni_satir_ekle(page):
                raise RuntimeError("GİB formunda yeni satır eklenemedi.")

    page.wait_for_selector("#submit:enabled", timeout=15000)
    page.click("#submit")

    try:
        _pdf_butonunu_bekle(page, PDF_BUTTON_TIMEOUT_MS)
    except Exception:
        _hata_kaniti_kaydet(page, tmp_dir, etiket)
        raise

    time.sleep(0.4)
    stamp = int(time.time() * 1000)
    excel_yolu = os.path.join(tmp_dir, f"{etiket}_{stamp}.xlsx")
    sonuclar = []

    try:
        with page.expect_download(timeout=45000) as xl_info:
            page.get_by_text("Excel'e Aktar").click()
        xl_info.value.save_as(excel_yolu)

        wb = load_workbook(excel_yolu, data_only=True)
        ws = wb.active
        for i in range(len(kalemler)):
            sonuclar.append(round(parse_gib_sayi(ws[f"G{3 + i}"].value), 2))
    finally:
        if os.path.exists(excel_yolu):
            try:
                os.remove(excel_yolu)
            except Exception:
                pass

    time.sleep(0.3)
    return sonuclar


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
            son_hata = str(e)
            if deneme == 1:
                break
            try:
                page = gib_sayfa_ac(context, page)
            except Exception as e2:
                son_hata = str(e2)
                break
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

        for adim in range(1, 5):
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
                break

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
