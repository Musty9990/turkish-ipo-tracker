"""
Halka Arz Takip ve Raporlama Sistemi
=====================================

Borsa İstanbul'daki güncel halka arzları otomatik olarak çekip,
profesyonel formatta Excel raporuna dönüştüren bir otomasyon aracı.

Üç katmanlı resilience mimarisi:
    1. Primary  : halkarz.com web scraping (requests + BeautifulSoup)
    2. Fallback : Playwright headless browser (JS-rendered siteler için)
    3. Demo     : Her iki kaynak da başarısızsa örnek veri

Author : Mustafa
License: MIT
"""

import os
import sys
import re
import logging
from datetime import datetime
from typing import List, Dict, Optional

import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ---------------------------------------------------------------------------
# Logging yapılandırması
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("halkarz")


# ---------------------------------------------------------------------------
# Sabitler
# ---------------------------------------------------------------------------
HALKARZ_URL = "https://halkarz.com/"
REQUEST_TIMEOUT = 15
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/120.0.0.0 Safari/537.36"
)


# ---------------------------------------------------------------------------
# KATMAN 1 : halkarz.com scraper (primary)
# ---------------------------------------------------------------------------
def scrape_halkarz_com() -> List[Dict]:
    """
    halkarz.com ana sayfasından 'Taslak Arzlar' bölümünü parse eder.

    Returns:
        Halka arz kayıtlarının listesi.

    Raises:
        requests.RequestException: Ağ hatası durumunda.
        ValueError: HTML yapısı beklenmeyen bir şekilde değiştiyse.
    """
    log.info("🌐 halkarz.com üzerinden canlı veri çekiliyor...")

    headers = {
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml",
        "Accept-Language": "tr-TR,tr;q=0.9",
    }

    response = requests.get(HALKARZ_URL, headers=headers, timeout=REQUEST_TIMEOUT)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    veriler: List[Dict] = []
    gorulen_sirketler = set()  # duplicate kontrolü için

    # halkarz.com'un her bir halka arz kaydı bir <li> içinde. Yapı:
    #   <li>
    #     <a href="..."><img></a>
    #     ENPRA            ← hisse kodu (düz text)
    #     <h3><a>Enpara Bank A.Ş.</a></h3>
    #     7 Nisan 2026     ← tarih (düz text)
    #   </li>
    #
    # Parser stratejisi: <li>'nin içindeki tüm string'leri topla, şirket adını
    # <h3>'ten al, kalan text node'larından hisse kodu + tarih çıkar.
    for li in soup.find_all("li"):
        baslik = li.find("h3")
        if not baslik:
            continue

        link = baslik.find("a")
        if not link or not link.get("href", "").startswith("https://halkarz.com/"):
            continue

        # Sadece gerçek halka arz sayfalarına linkleyenler kalsın.
        # Kategori/etiket sayfalarını at.
        href = link.get("href", "")
        if "/k/" in href or "/bist-endeks/" in href or href.rstrip("/") == "https://halkarz.com":
            continue

        sirket_adi = link.get_text(strip=True)
        if not sirket_adi or sirket_adi in gorulen_sirketler:
            continue

        # <li> içindeki tüm text node'larını topla (<h3> içindekiler hariç)
        bilgi_parcalari = _collect_text_outside_h3(li)

        hisse_kodu = _find_ticker(bilgi_parcalari)
        tarih = _find_date(bilgi_parcalari)

        if not tarih:
            # Tarihi olmayanlar "Başvuru Sürecinde", "Ertelenen" gibi bölümlerden;
            # bunları da almak istiyoruz ama durum farklı olacak.
            durum = _find_status_label(bilgi_parcalari) or "Planlanıyor"
            tarih = "-"
        else:
            durum = _derive_status(tarih)

        gorulen_sirketler.add(sirket_adi)
        veriler.append({
            "Hisse Kodu": hisse_kodu or "-",
            "Şirket": sirket_adi,
            "Tarih": tarih,
            "Durum": durum,
            "Kaynak": "halkarz.com",
        })

    if not veriler:
        raise ValueError("halkarz.com'dan veri parse edilemedi - HTML yapısı değişmiş olabilir.")

    log.info(f"✅ halkarz.com'dan {len(veriler)} kayıt alındı.")
    return veriler


def _collect_text_outside_h3(li_elem) -> List[str]:
    """
    Bir <li> içindeki tüm text parçalarını toplar, ama <h3> içindekileri atlar.
    Böylece şirket adı (h3 içinde) duplicate olmaz; kalan string'ler hisse kodu,
    tarih, durum gibi meta bilgileri içerir.
    """
    parcalar = []
    for node in li_elem.descendants:
        # String node mu?
        if not isinstance(node, str):
            continue
        # <h3>'ün içinde mi? Atla.
        if node.find_parent("h3"):
            continue
        metin = node.strip()
        if metin:
            parcalar.append(metin)
    return parcalar


def _find_ticker(parcalar: List[str]) -> Optional[str]:
    """Text parçalarından 3-6 harfli, tamamen büyük harf olan hisse kodunu arar."""
    for parca in parcalar:
        # "ENPRA", "MCARD" gibi standalone hisse kodları
        match = re.fullmatch(r"[A-Z]{3,6}", parca)
        if match:
            return match.group(0)
    return None


def _find_date(parcalar: List[str]) -> Optional[str]:
    """Text parçalarından içinde Türkçe ay adı geçen ilk string'i döndürür."""
    aylar = ("Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
             "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık")
    for parca in parcalar:
        if any(ay in parca for ay in aylar):
            return parca
    return None


def _find_status_label(parcalar: List[str]) -> Optional[str]:
    """Tarih yoksa durum etiketini (Başvuru Sürecinde, Ertelendi vs.) bulmaya çalışır."""
    etiketler = ("Başvuru Sürecinde", "Ertelendi", "İptal", "Onaylandı")
    for parca in parcalar:
        for etiket in etiketler:
            if etiket in parca:
                return etiket
    return None


def _derive_status(tarih_str: str) -> str:
    """Tarih metninden kaba bir durum tahmini yapar."""
    simdi = datetime.now()
    yil_match = re.search(r"(20\d{2})", tarih_str)
    if not yil_match:
        return "Belirsiz"
    yil = int(yil_match.group(1))

    if yil < simdi.year:
        return "Tamamlandı"
    if yil > simdi.year:
        return "Yaklaşan"
    # Aynı yıl - ay bazında bakılabilir ama kaba tahminle yeterli
    return "Yaklaşan"


# ---------------------------------------------------------------------------
# KATMAN 2 : Playwright fallback (JS-rendered siteler için)
# ---------------------------------------------------------------------------
def scrape_with_playwright() -> List[Dict]:
    """
    halkarz.com erişilemezse Playwright ile KAP sayfasını açmayı dener.

    Not: Playwright ve Chromium yüklü değilse ImportError fırlatır; bu durumda
    caller demo moduna düşer.
    """
    log.info("🎭 Playwright fallback deneniyor (headless browser)...")

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        raise RuntimeError(
            "Playwright yüklü değil. Kurulum: "
            "`pip install playwright && playwright install chromium`"
        )

    veriler: List[Dict] = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(user_agent=USER_AGENT)
        page.goto(HALKARZ_URL, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(2000)

        # Sayfanın HTML içeriğini al ve BeautifulSoup ile parse et
        html = page.content()
        browser.close()

    soup = BeautifulSoup(html, "html.parser")
    gorulen = set()
    for li in soup.find_all("li"):
        baslik = li.find("h3")
        if not baslik:
            continue
        link = baslik.find("a")
        if not link or not link.get("href", "").startswith("https://halkarz.com/"):
            continue
        href = link.get("href", "")
        if "/k/" in href or "/bist-endeks/" in href or href.rstrip("/") == "https://halkarz.com":
            continue
        sirket_adi = link.get_text(strip=True)
        if not sirket_adi or sirket_adi in gorulen:
            continue

        bilgi = _collect_text_outside_h3(li)
        hisse_kodu = _find_ticker(bilgi)
        tarih = _find_date(bilgi)

        if tarih:
            durum = _derive_status(tarih)
        else:
            durum = _find_status_label(bilgi) or "Planlanıyor"
            tarih = "-"

        gorulen.add(sirket_adi)
        veriler.append({
            "Hisse Kodu": hisse_kodu or "-",
            "Şirket": sirket_adi,
            "Tarih": tarih,
            "Durum": durum,
            "Kaynak": "halkarz.com (Playwright)",
        })

    if not veriler:
        raise ValueError("Playwright ile de veri parse edilemedi.")

    log.info(f"✅ Playwright ile {len(veriler)} kayıt alındı.")
    return veriler


# ---------------------------------------------------------------------------
# KATMAN 3 : Demo veri (son çare)
# ---------------------------------------------------------------------------
def demo_veri() -> List[Dict]:
    """Offline/test modu için örnek veri seti."""
    log.warning("⚠  Canlı kaynaklar erişilemedi - offline demo moduna geçiliyor.")
    return [
        {"Hisse Kodu": "ABCTK", "Şirket": "ABC Teknoloji A.Ş.",   "Tarih": "10 Nisan 2026",   "Durum": "Tamamlandı",    "Kaynak": "demo"},
        {"Hisse Kodu": "XYZEN", "Şirket": "XYZ Enerji A.Ş.",       "Tarih": "15 Nisan 2026",   "Durum": "Devam Ediyor",  "Kaynak": "demo"},
        {"Hisse Kodu": "DEFSG", "Şirket": "DEF Sağlık A.Ş.",       "Tarih": "20 Nisan 2026",   "Durum": "Yaklaşan",      "Kaynak": "demo"},
        {"Hisse Kodu": "GHIGD", "Şirket": "GHI Gıda A.Ş.",         "Tarih": "25 Nisan 2026",   "Durum": "Yaklaşan",      "Kaynak": "demo"},
        {"Hisse Kodu": "JKLIN", "Şirket": "JKL İnşaat A.Ş.",       "Tarih": "1 Mayıs 2026",    "Durum": "Yaklaşan",      "Kaynak": "demo"},
        {"Hisse Kodu": "MNOFN", "Şirket": "MNO Finans A.Ş.",       "Tarih": "5 Mayıs 2026",    "Durum": "Yaklaşan",      "Kaynak": "demo"},
        {"Hisse Kodu": "PQRKM", "Şirket": "PQR Kimya A.Ş.",        "Tarih": "10 Mayıs 2026",   "Durum": "Yaklaşan",      "Kaynak": "demo"},
    ]


# ---------------------------------------------------------------------------
# Orkestrasyon: katmanlı veri çekme
# ---------------------------------------------------------------------------
def get_halka_arz_verileri() -> List[Dict]:
    """
    Veri çekme stratejisini üç katmanlı yürütür.

    Returns:
        Her zaman bir liste döner - hiçbir zaman exception fırlatmaz.
    """
    # Katman 1
    try:
        return scrape_halkarz_com()
    except Exception as e:
        log.warning(f"Katman 1 (halkarz.com) başarısız: {e}")

    # Katman 2
    try:
        return scrape_with_playwright()
    except Exception as e:
        log.warning(f"Katman 2 (Playwright) başarısız: {e}")

    # Katman 3
    return demo_veri()


# ---------------------------------------------------------------------------
# Excel rapor oluşturma
# ---------------------------------------------------------------------------
DURUM_RENKLERI = {
    "Tamamlandı":         "C6EFCE",  # yeşil
    "Devam Ediyor":       "FFEB9C",  # sarı
    "Yaklaşan":           "DDEEFF",  # açık mavi
    "Planlanıyor":        "FFF2CC",  # krem
    "Başvuru Sürecinde":  "FCE4D6",  # şeftali
    "Ertelendi":          "F4CCCC",  # açık kırmızı
    "Belirsiz":           "E7E6E6",  # gri
}

BASLIK_RENGI = "1F4E79"
BASLIK_FONT  = Font(color="FFFFFF", bold=True, size=11)
INCE_KENAR   = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


def excel_raporu_olustur(veriler: List[Dict], output_dir: str = ".") -> str:
    """
    Veri listesini iki sayfalı (Liste + Özet) profesyonel Excel raporuna dönüştürür.

    Args:
        veriler: Halka arz kayıtlarının listesi.
        output_dir: Çıktı klasörü.

    Returns:
        Oluşturulan dosyanın tam yolu.
    """
    os.makedirs(output_dir, exist_ok=True)
    df = pd.DataFrame(veriler)
    tarih_str = datetime.now().strftime("%Y%m%d_%H%M")
    dosya_adi = os.path.join(output_dir, f"HalkaArzRaporu_{tarih_str}.xlsx")

    df.to_excel(dosya_adi, index=False, sheet_name="Halka Arz Listesi")

    wb = load_workbook(dosya_adi)
    _format_liste_sayfasi(wb.active)
    _ozet_sayfasi_ekle(wb, veriler)
    wb.save(dosya_adi)

    log.info(f"📄 Excel raporu oluşturuldu: {dosya_adi}")
    return dosya_adi


def _format_liste_sayfasi(ws) -> None:
    """Ana liste sayfasını başlık, durum renklendirme ve sütun genişlikleriyle süsler."""
    # Başlık satırı
    for hucre in ws[1]:
        hucre.fill = PatternFill(start_color=BASLIK_RENGI, end_color=BASLIK_RENGI, fill_type="solid")
        hucre.font = BASLIK_FONT
        hucre.alignment = Alignment(horizontal="center", vertical="center")
        hucre.border = INCE_KENAR

    ws.row_dimensions[1].height = 28

    # Durum sütununu bul
    durum_col = None
    for col in ws.iter_cols(1, ws.max_column, 1, 1):
        if col[0].value == "Durum":
            durum_col = col[0].column
            break

    # Veri satırları
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for hucre in row:
            hucre.border = INCE_KENAR
            hucre.alignment = Alignment(vertical="center")
        if durum_col:
            durum_hucre = row[durum_col - 1]
            renk = DURUM_RENKLERI.get(durum_hucre.value)
            if renk:
                durum_hucre.fill = PatternFill(start_color=renk, end_color=renk, fill_type="solid")
                durum_hucre.alignment = Alignment(horizontal="center", vertical="center")

    # Sütun genişlikleri: içerikteki en uzun değere göre
    for col in ws.columns:
        max_len = max((len(str(h.value)) for h in col if h.value), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

    # Filtre + donmuş başlık
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"


def _ozet_sayfasi_ekle(wb, veriler: List[Dict]) -> None:
    """İkinci sayfa: rapor özeti, istatistikler ve kaynak bilgisi."""
    ws = wb.create_sheet("Özet")

    ws["A1"] = "HALKA ARZ TAKİP RAPORU"
    ws["A1"].font = Font(bold=True, size=16, color=BASLIK_RENGI)
    ws.merge_cells("A1:B1")

    satirlar = [
        ("Rapor Tarihi:",  datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Toplam Kayıt:",  len(veriler)),
        ("Tamamlanan:",    sum(1 for v in veriler if v.get("Durum") == "Tamamlandı")),
        ("Devam Eden:",    sum(1 for v in veriler if v.get("Durum") == "Devam Ediyor")),
        ("Yaklaşan:",      sum(1 for v in veriler if v.get("Durum") == "Yaklaşan")),
        ("Veri Kaynağı:",  veriler[0].get("Kaynak", "-") if veriler else "-"),
    ]

    for i, (etiket, deger) in enumerate(satirlar, start=3):
        ws.cell(row=i, column=1, value=etiket).font = Font(bold=True)
        ws.cell(row=i, column=2, value=deger)

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 30


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> int:
    log.info("🚀 Halka Arz Takip Sistemi başlatıldı")
    log.info("=" * 60)

    veriler = get_halka_arz_verileri()
    log.info(f"📊 Toplam {len(veriler)} kayıt işlenecek.")

    dosya = excel_raporu_olustur(veriler)

    log.info("=" * 60)
    log.info("🎉 İşlem tamamlandı.")
    log.info(f"📁 Dosya konumu: {os.path.abspath(dosya)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
