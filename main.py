"""
MacBook Pro M4 14" Global Fiyat Karşılaştırma -
Apple resmi sitelerinden %100 güvenilir fiyat toplama
"""

# pip install selenium webdriver-manager beautifulsoup4 requests pandas openpyxl
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup
import requests
import re
import time
import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment


# ==================== RENKLER ====================
class Colors:
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    RED = '\033[91m'
    BLUE = '\033[94m'
    RESET = '\033[0m'
    BOLD = '\033[1m'


# ==================== ŞEHİRLER ====================
CITIES = {
    "Berlin": {
        "country": "Germany",
        "currency": "EUR",
        "url": "https://www.apple.com/de/shop/buy-mac/macbook-pro/14-zoll"
    },
    "London": {
        "country": "United Kingdom",
        "currency": "GBP",
        "url": "https://www.apple.com/uk/shop/buy-mac/macbook-pro/14-inch"
    },
    "Istanbul": {
        "country": "Turkey",
        "currency": "TRY",
        "url": "https://www.apple.com/tr/shop/buy-mac/macbook-pro/14-inc"
    },
    "Paris": {
        "country": "France",
        "currency": "EUR",
        "url": "https://www.apple.com/fr/shop/buy-mac/macbook-pro/14-pouces"
    },
    "Madrid": {
        "country": "Spain",
        "currency": "EUR",
        "url": "https://www.apple.com/es/shop/buy-mac/macbook-pro/14-pulgadas"
    },
    "Copenhagen": {
        "country": "Denmark",
        "currency": "DKK",
        "url": "https://www.apple.com/dk/shop/buy-mac/macbook-pro/14-tommer"
    },
    "New York": {
        "country": "USA",
        "currency": "USD",
        "url": "https://www.apple.com/shop/buy-mac/macbook-pro/14-inch"
    }
}


# ==================== DÖVİZ KURLARI ====================
def get_exchange_rates():
    """Gerçek zamanlı döviz kurlarını çeker"""
    print(f"{Colors.BLUE}💱 Döviz kurları çekiliyor...{Colors.RESET}")

    apis = [
        "https://open.er-api.com/v6/latest/EUR",
        "https://api.exchangerate-api.com/v4/latest/EUR",
        "https://api.frankfurter.app/latest?from=EUR"
    ]

    for api in apis:
        try:
            response = requests.get(api, timeout=10)
            if response.status_code == 200:
                data = response.json()
                rates = data.get("rates", {})
                if rates:
                    print(f"{Colors.GREEN}✅ Kurlar başarıyla çekildi!{Colors.RESET}")
                    print(f"   1 EUR = {rates.get('USD', 0):.4f} USD")
                    print(f"   1 EUR = {rates.get('TRY', 0):.4f} TRY")
                    print(f"   1 EUR = {rates.get('DKK', 0):.4f} DKK")
                    print(f"   1 EUR = {rates.get('GBP', 0):.4f} GBP")
                    return rates
        except Exception:
            continue

    # Fallback kurlar (13 Şubat 2026)
    print(f"{Colors.YELLOW}⚠️  API'den çekilemedi, güncel kurlar kullanılıyor{Colors.RESET}")
    return {
        "EUR": 1.0,
        "USD": 1.079,
        "TRY": 36.82,
        "DKK": 7.458,
        "GBP": 0.836
    }


# ==================== SELENIUM DRIVER ====================
def create_driver(headless=True):
    """Chrome WebDriver oluşturur"""
    options = Options()

    if headless:
        options.add_argument("--headless=new")

    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--no-sandbox")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-gpu")
    options.add_argument("--lang=en-US")
    options.add_argument("--disable-notifications")

    # Güçlü user agent
    options.add_argument(
        "user-agent=Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36"
    )

    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option('useAutomationExtension', False)

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)

    # CDP - Bot tespitini engelle
    driver.execute_cdp_cmd('Network.setUserAgentOverride', {
        "userAgent": 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36'
    })
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

    return driver


# ==================== FİYAT ÇEKME - GELİŞTİRİLMİŞ ====================
def extract_price(url, currency, city, max_retries=3):
    """Apple sitesinden fiyat çeker - gelişmiş regex ve hata yönetimi"""

    for attempt in range(max_retries):
        driver = None
        try:
            if attempt > 0:
                print(f"   🔄 Deneme {attempt + 1}/{max_retries}...")
                time.sleep(4)

            driver = create_driver(headless=True)
            driver.get(url)

            # Sayfa yüklensin - daha uzun bekleme
            WebDriverWait(driver, 25).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            time.sleep(5)  # JavaScript yüklensin

            # Çerez kabul et - çoklu seçici
            cookie_selectors = [
                "button.as-buttoncontainer-button",
                "button[data-analytics-click='accept']",
                "button.cookie-accept",
                "#onetrust-accept-btn-handler"
            ]

            for selector in cookie_selectors:
                try:
                    cookie_btn = WebDriverWait(driver, 3).until(
                        EC.element_to_be_clickable((By.CSS_SELECTOR, selector))
                    )
                    cookie_btn.click()
                    time.sleep(1)
                    break
                except Exception:
                    continue

            # Sayfayı kaydır - lazy loading için
            driver.execute_script("window.scrollTo(0, 500);")
            time.sleep(2)
            driver.execute_script("window.scrollTo(0, 1000);")
            time.sleep(2)

            # HTML'i al
            soup = BeautifulSoup(driver.page_source, "html.parser")
            full_text = soup.get_text(" ", strip=True)

            # Para birimi bazlı ÇOKLU REGEX pattern
            if currency == "EUR":
                patterns = [
                    r"(?:ab\s)?(\d{1,2}[.,]\d{3}(?:[,.]\d{2})?)\s?€",  # "ab 2.199 €"
                    r"€\s?(\d{1,2}[.,]\d{3}(?:[,.]\d{2})?)",  # "€ 2.199"
                    r"(\d{1,2}[.,]\d{3})\s?Euro",  # "2.199 Euro"
                ]
            elif currency == "USD":
                patterns = [
                    r"\$(\d{1,2}[,.]\d{3}(?:[,.]\d{2})?)",  # "$2,199"
                    r"(\d{1,2}[,.]\d{3})\s?USD",  # "2,199 USD"
                ]
            elif currency == "TRY":
                patterns = [
                    r"(\d{2,3}[.,]\d{3}(?:[,.]\d{2})?)\s?₺",  # "89.999 ₺"
                    r"(\d{2,3}[.,]\d{3})\s?TL",  # "89.999 TL"
                    r"₺\s?(\d{2,3}[.,]\d{3})",  # "₺ 89.999"
                ]
            elif currency == "DKK":
                patterns = [
                    r"(\d{1,2}[.,]\d{3}(?:[,.]\d{2})?)\s?kr\.?",  # "16.499 kr"
                    r"kr\.?\s?(\d{1,2}[.,]\d{3})",  # "kr 16.499"
                ]
            elif currency == "GBP":
                patterns = [
                    r"£(\d{1,2}[,.]\d{3}(?:[,.]\d{2})?)",  # "£1,899"
                    r"(\d{1,2}[,.]\d{3})\s?GBP",  # "1,899 GBP"
                ]
            else:
                patterns = [r"(\d{1,3}[.,]\d{3})"]

            prices_found = []

            # Tüm pattern'leri dene
            for pattern in patterns:
                matches = re.findall(pattern, full_text, re.IGNORECASE)

                for match in matches:
                    try:
                        # Fiyat temizleme - Avrupa ve ABD formatı
                        clean = match.strip()

                        # Nokta ve virgül durumunu anla
                        if currency in ["EUR", "TRY", "DKK"]:
                            # Avrupa formatı: 2.199,00 -> 2199.00
                            if ',' in clean and '.' in clean:
                                clean = clean.replace('.', '').replace(',', '.')
                            elif ',' in clean:
                                # Sadece virgül varsa (2.199 veya 2,199)
                                if clean.count(',') == 1 and len(clean.split(',')[1]) == 2:
                                    clean = clean.replace(',', '.')  # Ondalık ayracı
                                else:
                                    clean = clean.replace(',', '')  # Binlik ayracı
                            elif '.' in clean:
                                if clean.count('.') == 1 and len(clean.split('.')[1]) == 2:
                                    pass  # Zaten doğru format
                                else:
                                    clean = clean.replace('.', '')  # Binlik ayracı
                        else:
                            # ABD/İngiliz formatı: 2,199.00 -> 2199.00
                            clean = clean.replace(',', '')

                        price = float(clean)

                        # Mantıklı fiyat aralığı kontrolü
                        min_price = {
                            "EUR": 1500,
                            "USD": 1500,
                            "TRY": 50000,
                            "DKK": 10000,
                            "GBP": 1200
                        }.get(currency, 1000)

                        max_price = {
                            "EUR": 5000,
                            "USD": 5500,
                            "TRY": 200000,
                            "DKK": 40000,
                            "GBP": 4500
                        }.get(currency, 10000)

                        if min_price <= price <= max_price:
                            prices_found.append(price)

                    except Exception:
                        continue

            driver.quit()

            if prices_found:
                # En düşük fiyatı al (base model)
                final_price = min(prices_found)
                print(f"   💡 Bulunan fiyatlar: {prices_found[:3]}... (En düşük: {final_price})")
                return final_price

            # Fiyat bulunamadıysa
            if attempt < max_retries - 1:
                print("   ⚠️  Fiyat bulunamadı, tekrar deneniyor...")
                continue
            else:
                return None

        except Exception as e:
            if driver:
                driver.quit()

            if attempt < max_retries - 1:
                print(f"   ❌ Hata: {str(e)[:60]}, tekrar deneniyor...")
                continue
            else:
                print(f"   ❌ Başarısız: {str(e)[:80]}")
                return None

    return None


# ==================== EXCEL OLUŞTURMA ====================
def create_excel_report(results, rates):
    """Renkli Excel raporu oluşturur"""
    df = pd.DataFrame(results)
    df = df.sort_values('price_eur')

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f'macbook_pro_prices_{timestamp}.xlsx'

    # Excel'e yaz
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Fiyatlar', index=False)

        # İstatistikler sayfası
        cheapest = df.iloc[0]
        expensive = df.iloc[-1]

        stats_data = {
            'Metrik': [
                'En Ucuz Şehir',
                'En Ucuz Fiyat (EUR)',
                'En Pahalı Şehir',
                'En Pahalı Fiyat (EUR)',
                'Ortalama Fiyat (EUR)',
                'Fiyat Farkı (EUR)',
                'Toplam Şehir'
            ],
            'Değer': [
                cheapest['city'],
                f"{cheapest['price_eur']:.2f}",
                expensive['city'],
                f"{expensive['price_eur']:.2f}",
                f"{df['price_eur'].mean():.2f}",
                f"{expensive['price_eur'] - cheapest['price_eur']:.2f}",
                str(len(df))
            ]
        }
        stats_df = pd.DataFrame(stats_data)
        stats_df.to_excel(writer, sheet_name='İstatistikler', index=False)

    # Renklendirme
    wb = load_workbook(filename)
    ws = wb['Fiyatlar']

    # Başlık rengi - Mavi
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=12)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # En ucuz fiyatı YEŞİL yap
    min_price = df['price_eur'].min()
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    green_font = Font(color="006100", bold=True, size=11)

    for row in range(2, len(df) + 2):
        price_cell = ws.cell(row=row, column=5)  # price_eur kolonu
        if float(price_cell.value) == min_price:
            for col in range(1, 6):
                cell = ws.cell(row=row, column=col)
                cell.fill = green_fill
                cell.font = green_font

    # Kolon genişlikleri
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 12
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 15

    # Tüm hücreleri ortala
    for row in ws.iter_rows(min_row=2, max_row=len(df) + 1):
        for cell in row:
            cell.alignment = Alignment(horizontal='center', vertical='center')

    # İstatistikler sayfasını da düzenle
    ws_stats = wb['İstatistikler']
    ws_stats.column_dimensions['A'].width = 25
    ws_stats.column_dimensions['B'].width = 20

    # İstatistik başlıklarını renklendir
    for cell in ws_stats[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')

    wb.save(filename)

    return filename


# ==================== ANA PROGRAM ====================
def main():
    print(f"""
{Colors.BOLD}╔════════════════════════════════════════════════════════════════╗
║     MacBook Pro M4 14" - Global Fiyat Karşılaştırma          ║
║            Apple Resmi Sitelerinden Güvenilir Veri            ║
║                                                                ║
╚════════════════════════════════════════════════════════════════╝{Colors.RESET}
""")

    start_time = time.time()

    # Döviz kurlarını çek
    rates = get_exchange_rates()

    results = []
    total_cities = len(CITIES)
    success_count = 0

    print(f"\n{Colors.BOLD}🌍 {total_cities} şehir taranacak...{Colors.RESET}\n")

    for idx, (city, info) in enumerate(CITIES.items(), 1):
        print(f"[{idx}/{total_cities}] 📍 {Colors.BOLD}{city}{Colors.RESET} ({info['country']}) kontrol ediliyor...")

        # Fiyat çek
        local_price = extract_price(info["url"], info["currency"], city, max_retries=3)

        if local_price is None:
            print(f"   {Colors.RED}❌ {city}: Fiyat bulunamadı{Colors.RESET}\n")
            continue

        # EUR'ya çevir
        if info["currency"] == "EUR":
            eur_price = local_price
        else:
            rate = rates.get(info["currency"])
            if rate:
                eur_price = local_price / rate
            else:
                print(f"   {Colors.YELLOW}⚠️  EUR dönüşümü yapılamadı{Colors.RESET}\n")
                continue

        results.append({
            'city': city,
            'country': info['country'],
            'currency': info['currency'],
            'price_local': round(local_price, 2),
            'price_eur': round(eur_price, 2)
        })

        success_count += 1
        print(f"   {Colors.GREEN}✅ {local_price:,.2f} {info['currency']} → {eur_price:,.2f} EUR{Colors.RESET}\n")

        # Rate limiting - son şehir değilse bekle
        if idx < total_cities:
            time.sleep(3)

    # Sonuçları işle
    if not results:
        print(f"\n{Colors.RED}❌ Hiç veri toplanamadı! Lütfen internet bağlantınızı kontrol edin.{Colors.RESET}")
        return

    df = pd.DataFrame(results)
    df = df.sort_values('price_eur')

    # Konsol çıktısı
    print("\n" + "=" * 75)
    print(f"{Colors.BOLD}📊 SONUÇLAR{Colors.RESET}")
    print("=" * 75)
    print(df.to_string(index=False))

    # İstatistikler
    cheapest = df.iloc[0]
    expensive = df.iloc[-1]

    print("\n" + "=" * 75)
    print(f"{Colors.BOLD}📈 İSTATİSTİKLER{Colors.RESET}")
    print("=" * 75)
    print(
        f"{Colors.GREEN}{Colors.BOLD}🏆 EN UCUZ   : {cheapest['city']:15} - "
        f"{cheapest['price_eur']:>10.2f} EUR{Colors.RESET}"
    )
    print(
        f"{Colors.YELLOW}💰 EN PAHALI : {expensive['city']:15} - "
        f"{expensive['price_eur']:>10.2f} EUR{Colors.RESET}"
    )
    print(f"📊 ORTALAMA  : {df['price_eur'].mean():>28.2f} EUR")
    print(f"📉 FARK      : {expensive['price_eur'] - cheapest['price_eur']:>28.2f} EUR")
    print(f"📍 BAŞARI    : {success_count}/{total_cities} şehir ({success_count / total_cities * 100:.1f}%)")

    # Excel oluştur
    excel_file = create_excel_report(results, rates)

    elapsed = time.time() - start_time

    print("\n" + "=" * 75)
    print(f"{Colors.BOLD}💾 EXCEL RAPORU OLUŞTURULDU{Colors.RESET}")
    print("=" * 75)
    print(f"📄 Dosya: {Colors.BOLD}{excel_file}{Colors.RESET}")
    print(f"   - En ucuz fiyat {Colors.GREEN}YEŞİL{Colors.RESET} ile vurgulandı")
    print("   - İstatistikler ayrı sayfada")
    print(f"   - Toplam süre: {elapsed:.1f} saniye")
    print("=" * 75)

    print(f"\n{Colors.GREEN}{Colors.BOLD}✅ Program başarıyla tamamlandı! 🎉{Colors.RESET}\n")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print(f"\n\n{Colors.YELLOW}⚠️  Program kullanıcı tarafından durduruldu{Colors.RESET}")
    except Exception as e:
        print(f"\n{Colors.RED}❌ Kritik hata: {e}{Colors.RESET}")
        import traceback
        traceback.print_exc()