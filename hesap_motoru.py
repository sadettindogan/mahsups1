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

DEFAULT_TIMEOUT_MS = int(os.environ.get("GIB_TIMEOUT_MS", "25000"))
RESULT_TIMEOUT_MS = int(os.environ.get("GIB_RESULT_TIMEOUT_MS", "35000"))

RATE_LIMIT_KEYWORDS = (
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
    """GİB istek limiti veya engeli algılandığında fırlatılır."""


class GibMotorError(RuntimeError):
    """GİB otomasyon/okuma hatası için aşama bilgisi taşır."""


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
        raise ValueError("Boş sayısal değer")
    if isinstance(val, (int, float)):
        return float(val)
    s = (
        str(val)
        .replace("TL", "")
        .replace("₺", "")
        .replace("\xa0", "")
        .replace(" ", "")
        .strip()
    )
    if not s:
        raise ValueError("Boş sayısal metin")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    return float(s)


def _sayfa_uyarisi_bul(page):
    selectors = (
        "[role='alert']",
        ".MuiAlert-message",
        ".MuiSnackbarContent-message",
        ".ant-message-notice-content",
    )
    bulunan = []
    for sel in selectors:
        try:
            for loc in page.locator(sel).all():
                if loc.is_visible():
                    txt = " ".join((loc.inner_text() or "").split()).strip()
                    if txt and txt not in bulunan:
                        bulunan.append(txt[:300])
        except Exception:
            continue
    if not bulunan:
        return None
    birlesik = " | ".join(bulunan)
    low = birlesik.lower()
    if any(k in low for k in RATE_LIMIT_KEYWORDS):
        raise GibRateLimitError(f"GİB rate limit: {birlesik}")
    return birlesik


def gib_sayfa_ac(context, eski_page=None, headless_hint=None):
    if eski_page is not None:
        try:
            eski_page.close()
        except Exception:
            pass
    page = context.new_page()
    page.set_default_timeout(DEFAULT_TIMEOUT_MS)
    try:
        page.goto(GIB_URL, wait_until="domcontentloaded", timeout=45000)
        try:
            page.wait_for_load_state("networkidle", timeout=20000)
        except Exception:
            pass
        page.wait_for_selector("input[id^='odenecekMiktar']", state="visible", timeout=25000)
        _sayfa_uyarisi_bul(page)
        time.sleep(0.4)
        return page
    except GibRateLimitError:
        raise
    except Exception as e:
        raise GibMotorError(f"[NAV] GİB sayfası açılamadı: {type(e).__name__}: {e}") from e


def _form_satir_sayisi(page) -> int:
    return page.locator("input[id^='odenecekMiktar']").count()


def _yeni_satir_ekle(page) -> None:
    once = _form_satir_sayisi(page)
    btn = page.locator("button[aria-label='add']").first
    btn.wait_for(state="visible", timeout=10000)
    btn.scroll_into_view_if_needed()
    btn.click()
    deadline = time.monotonic() + 6.0
    while time.monotonic() < deadline:
        if _form_satir_sayisi(page) > once:
            return
        time.sleep(0.2)
    raise GibMotorError("[FORM] Yeni satır eklenemedi.")


def _gecikme_tipi_ayarla(page, idx: int) -> None:
    # 0-tabanlı form alanında id genelde gecikmeTipi1 olur
    candidates = [f"#gecikmeTipi{idx + 1}", f"#gecikmeTipi{idx}"]
    for sel in candidates:
        loc = page.locator(sel)
        if loc.count() == 0:
            continue
        mevcut_input = page.locator(f"input[name='{sel.lstrip('#')}']")
        if mevcut_input.count() > 0:
            val = (mevcut_input.first.get_attribute("value") or "").lower()
            if "gecikme" in val or "zam" in val:
                return
        box = loc.first
        box.scroll_into_view_if_needed()
        box.click()
        time.sleep(0.3)
        page.wait_for_selector("ul[role='listbox']", timeout=8000)
        secenek = page.locator("li[data-value='Gecikme Zammı'], li:has-text('Gecikme Zammı')")
        if secenek.count() > 0:
            secenek.first.click()
        else:
            page.keyboard.press("Escape")
        return


def _formu_temizle(page) -> None:
    reset_btn = page.locator("#reset")
    if reset_btn.count() > 0 and reset_btn.first.is_visible():
        reset_btn.first.click()
        page.wait_for_selector("input[id^='odenecekMiktar']", state="visible", timeout=15000)
        time.sleep(0.3)


def _sonucu_bekle(page) -> str | None:
    deadline = time.monotonic() + (RESULT_TIMEOUT_MS / 1000.0)
    son_uyari = None
    while time.monotonic() < deadline:
        uyari = _sayfa_uyarisi_bul(page)  # GibRateLimitError doğrudan çıkar
        if uyari:
            son_uyari = uyari
        pdf_btn = page.locator("#exportPdfButton")
        if pdf_btn.count() > 0:
            try:
                if pdf_btn.first.is_visible() and pdf_btn.first.is_enabled():
                    return son_uyari
            except Exception:
                pass
        time.sleep(0.35)
    ek = f" (Uyarı: {son_uyari})" if son_uyari else ""
    raise GibMotorError(f"[SONUC] Hesaplama sonucu zamanında oluşmadı{ek}.")


def _ekrandan_zam_oku(page, adet: int):
    # Sayfada tablo/sonuç satırında gecikme zammı görünüyorsa hızlıca oku
    try:
        rows = page.locator("table tbody tr")
        if rows.count() >= adet:
            out = []
            for i in range(adet):
                cells = [c.inner_text().strip() for c in rows.nth(i).locator("td").all()]
                if len(cells) >= 7:
                    out.append(round(parse_gib_sayi(cells[6]), 2))
            if len(out) == adet:
                return out
    except Exception:
        pass
    return None


def _excelden_zam_oku(page, tmp_dir: str, etiket: str, adet: int) -> list[float]:
    stamp = int(time.time() * 1000)
    excel_yolu = os.path.join(tmp_dir, f"{etiket}_{stamp}.xlsx")
    try:
        with page.expect_download(timeout=45000) as dl_info:
            page.get_by_text("Excel'e Aktar").first.click()
        dl_info.value.save_as(excel_yolu)

        wb = load_workbook(excel_yolu, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            raise GibMotorError("[EXCEL] İndirilen Excel boş.")

        header_r = None
        zam_c = None
        for r_i, row in enumerate(rows[:10]):
            for c_i, cell in enumerate(row):
                t = str(cell or "").lower()
                if "gecikme" in t or "zam" in t:
                    header_r = r_i
                    zam_c = c_i
                    break
            if header_r is not None:
                break

        sonuclar = []
        if header_r is not None and zam_c is not None:
            for i in range(adet):
                satir = rows[header_r + 1 + i]
                sonuclar.append(round(parse_gib_sayi(satir[zam_c]), 2))
            return sonuclar

        for i in range(adet):
            sonuclar.append(round(parse_gib_sayi(ws[f"G{3 + i}"].value), 2))
        return sonuclar
    except GibRateLimitError:
        raise
    except GibMotorError:
        raise
    except Exception as e:
        raise GibMotorError(f"[EXCEL] Okuma hatası: {type(e).__name__}: {e}") from e
    finally:
        if os.path.exists(excel_yolu):
            try:
                os.remove(excel_yolu)
            except Exception:
                pass


def gib_grup_sorgu(
    page,
    tmp_dir: str,
    kalemler: list[tuple[float, date, date]],
    etiket: str = "grup",
    reset_yap: bool = True,
) -> list[float]:
    if reset_yap:
        _formu_temizle(page)

    try:
        for idx, (miktar, vade, odeme) in enumerate(kalemler):
            while _form_satir_sayisi(page) <= idx:
                _yeni_satir_ekle(page)
            if idx == 0:
                _gecikme_tipi_ayarla(page, idx)

            miktar_inp = page.locator("input[id^='odenecekMiktar']").nth(idx)
            vade_inp = page.locator("input[id^='vadeTarihi']").nth(idx)
            odeme_inp = page.locator("input[id^='odemeTarihi']").nth(idx)

            miktar_inp.click()
            miktar_inp.fill("")
            miktar_inp.fill(miktar_tr_str(miktar))

            vade_inp.click()
            vade_inp.fill("")
            vade_inp.fill(tarih_str(vade))
            page.keyboard.press("Escape")

            odeme_inp.click()
            odeme_inp.fill("")
            odeme_inp.fill(tarih_str(odeme))
            page.keyboard.press("Escape")
    except GibRateLimitError:
        raise
    except GibMotorError:
        raise
    except Exception as e:
        raise GibMotorError(f"[FORM] Alan doldurma hatası: {type(e).__name__}: {e}") from e

    try:
        submit = page.locator("#submit")
        submit.wait_for(state="visible", timeout=15000)
        submit.click()
    except GibRateLimitError:
        raise
    except Exception as e:
        raise GibMotorError(f"[SUBMIT] Gönderim hatası: {type(e).__name__}: {e}") from e

    _sonucu_bekle(page)
    time.sleep(0.35)

    ekran_sonucu = _ekrandan_zam_oku(page, len(kalemler))
    if ekran_sonucu is not None:
        return ekran_sonucu
    return _excelden_zam_oku(page, tmp_dir, etiket, len(kalemler))


def gib_sorgu_kurtarmali(context, page, tmp_dir, kalemler, etiket, ilk_mi=False):
    try:
        sonuc = gib_grup_sorgu(
            page,
            tmp_dir,
            kalemler,
            etiket=etiket,
            reset_yap=not ilk_mi,
        )
        return sonuc, page, None
    except GibRateLimitError:
        raise
    except Exception as e:
        # İlk denemede sayfa tazeleyip tek bir kurtarma sorgusu dene
        try:
            page = gib_sayfa_ac(context, page)
            sonuc = gib_grup_sorgu(
                page,
                tmp_dir,
                kalemler,
                etiket=f"{etiket}_retry",
                reset_yap=False,
            )
            return sonuc, page, None
        except GibRateLimitError:
            raise
        except Exception as e2:
            return [0.0] * len(kalemler), page, f"{e} || kurtarma: {e2}"


def _playwright_baslat(headless: bool = True):
    p = sync_playwright().start()
    launch_kwargs = dict(
        headless=headless,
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
        headless = bool(kwargs.get("headless", True))
        tmp_dir = tempfile.mkdtemp()
        p, browser, context, page = _playwright_baslat(headless=headless)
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
        headless = bool(kwargs.get("headless", True))
        tmp_dir = tempfile.mkdtemp()
        p, browser, context, page = _playwright_baslat(headless=headless)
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
