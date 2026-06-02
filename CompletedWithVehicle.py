import os, re, time, glob, shutil, pandas as pd, hashlib
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    NoSuchElementException,
    TimeoutException,
    ElementClickInterceptedException,
    StaleElementReferenceException,
)
from selenium.webdriver.common.keys import Keys

# ────────────────────────────────────────────────────────────────
# CONFIG
# ────────────────────────────────────────────────────────────────
chromedriver_path = r"C:\Users\FMM\Desktop\selenium\chromedriver-win64\chromedriver.exe"
download_dir = r"C:\FMM\Desktop\Downloads"
renamed_dir = r"C:\FMM\Desktop\Selenium\Completed_Renamed_November"
pages_to_scrape = 12
existing_file = "Completed_November.xlsx"

# Set to True to ignore existing records and re-scrape everything
FORCE_RESCRAPE = False

os.makedirs(renamed_dir, exist_ok=True)
os.makedirs(download_dir, exist_ok=True)

MAX_COMP = 48           # per-folder component cap
MAX_FILE_BASE = 120     # filename (without .pdf) cap
ABS_PATH_SOFT_LIMIT = 240

# ────────────────────────────────────────────────────────────────
# SELENIUM
# ────────────────────────────────────────────────────────────────
options = Options()
# REMOVED: Binary location line - Chrome auto-detects
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")
import random
options.add_argument(f"--remote-debugging-port={random.randint(9223, 9999)}")

prefs = {
    "plugins.always_open_pdf_externally": True,
    "download.default_directory": download_dir,
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "safebrowsing.enabled": True,
}
options.add_experimental_option("prefs", prefs)

driver = webdriver.Chrome(service=Service(chromedriver_path), options=options)
wait = WebDriverWait(driver, 10)

# ────────────────────────────────────────────────────────────────
# HELPERS
# ────────────────────────────────────────────────────────────────

def safe_filename(txt, limit=50):
    txt = re.sub(r'[<>:"/\\|?*]', '_', str(txt))
    txt = re.sub(r'\s+', ' ', txt).strip()
    txt = txt.rstrip(' .')
    return txt[:limit] if len(txt) > limit else txt

def shorten_with_hash(s: str, limit: int) -> str:
    if len(s) <= limit:
        return s
    h = hashlib.sha1(s.encode('utf-8')).hexdigest()[:10]
    keep = max(0, limit - 11)
    return s[:keep] + '_' + h

def win_long(path: str) -> str:
    path = os.path.abspath(path)
    prefix = "\\\\?\\"
    return f"{prefix}{path}" if not path.startswith(prefix) else path

def table_cells(row_el):
    return row_el.find_elements(By.TAG_NAME, "td")

def pdf_manifest_ids(root):
    ids = set()
    for _, _, files in os.walk(root):
        ids.update(f.split("_", 1)[0] for f in files if f.lower().endswith(".pdf"))
    return ids

def js_click(el):
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    try:
        driver.execute_script("arguments[0].click();", el)
    except ElementClickInterceptedException:
        el.click()

def wait_for_page_load(timeout=30, post_wait=2):
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading"))
        )
    except:
        pass
    time.sleep(post_wait)

# ────────────────────────────────────────────────────────────────
# MODAL HANDLER - FIXED to use row index
# ────────────────────────────────────────────────────────────────
def grab_manifest(row_index, manifest_id, manifest_date, company, site, download_pdf=True, retries=3):
    for attempt in range(retries):
        try:
            # Get fresh row element by index
            row_els = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
            if row_index >= len(row_els):
                return "", "", ""
            row_el = row_els[row_index]
            
            body = driver.find_element(By.TAG_NAME, "body")
            body.send_keys(Keys.ESCAPE)
            time.sleep(0.3)

            toggle = WebDriverWait(row_el, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH, './/a[contains(@class,"dropdown-toggle")]')
                )
            )
            js_click(toggle)
            time.sleep(0.5)

            # Re-fetch row after dropdown opens
            row_els = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
            row_el = row_els[row_index]
            
            view_btn = WebDriverWait(row_el, 10).until(
                EC.element_to_be_clickable(
                    (By.XPATH, ".//a[contains(@data-bind,'viewManifest')]")
                )
            )
            js_click(view_btn)

            table = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH,
                     "/html/body/div[1]/div[2]/div[2]/div/div[5]/div/div/div/"
                     "div[1]/div[3]/div[3]/div[2]/div[5]/table")
                )
            )
            waste = table.find_element(By.XPATH, "./tbody/tr[1]/td[1]").text.strip()
            weight = table.find_element(By.XPATH, "./tbody/tr[1]/td[3]").text.strip()

            vehicle_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH, "//input[contains(@data-bind, 'VehicleNumber')]")
                )
            )
            vehicle_number = vehicle_input.get_attribute("value").strip()

            iso_date = pd.to_datetime(manifest_date, dayfirst=True, errors='coerce')
            iso_date = iso_date.strftime("%Y-%m-%d") if pd.notnull(iso_date) else "unknown-date"

            if download_pdf:
                before = set(glob.glob(os.path.join(download_dir, "*.pdf")))
                driver.find_element(By.ID, "btnPrint").click()

                t_end = time.time() + 30
                pdf_path = None
                while time.time() < t_end:
                    diff = set(glob.glob(os.path.join(download_dir, "*.pdf"))) - before
                    if diff:
                        pdf_path = diff.pop()
                        break
                    time.sleep(1)
                
                if pdf_path:
                    comp_s  = safe_filename(company, MAX_COMP)
                    site_s  = safe_filename(site,   MAX_COMP)
                    waste_s = safe_filename(waste,  MAX_COMP)
                    date_s  = safe_filename(iso_date, 10)

                    stem = f"{manifest_id}_{date_s}_{comp_s}_{site_s}_{waste_s}"
                    stem = shorten_with_hash(stem, MAX_FILE_BASE)
                    dst  = os.path.join(renamed_dir, stem + ".pdf")

                    os.makedirs(renamed_dir, exist_ok=True)
                    shutil.move(win_long(pdf_path), win_long(dst))
                    print(f"  PDF saved: {manifest_id}")

            close_btn = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "div.CloseMaifestView"))
            )
            js_click(close_btn)
            
            # Wait for modal to close
            try:
                WebDriverWait(driver, 5).until(
                    EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.CloseMaifestView"))
                )
            except:
                pass
            time.sleep(2)
            
            return waste, weight, vehicle_number

        except StaleElementReferenceException as err:
            print(f"  Stale element on {manifest_id}, attempt {attempt + 1}/{retries}")
            if attempt == retries - 1:
                with open("logs.txt", "a", encoding="utf-8") as log:
                    log.write(f"ERROR {manifest_id}: Stale element\n")
                return "", "", ""
            time.sleep(2)
        except (NoSuchElementException, TimeoutException) as err:
            if attempt == retries - 1:
                with open("logs.txt", "a", encoding="utf-8") as log:
                    log.write(f"ERROR {manifest_id}: {err!r}\n")
                return "", "", ""
            time.sleep(1)

# ────────────────────────────────────────────────────────────────
# LOGIN & NAVIGATION
# ────────────────────────────────────────────────────────────────
try:
    print("Logging in...")
    driver.get("https://elicensing.tadweer.ae/EServices/en/Default/Login")
    driver.find_element(By.NAME, "Username").send_keys("CN-1691794")
    driver.find_element(By.NAME, "Password").send_keys("lqAZtNd")
    driver.find_element(By.NAME, "Submit").click()
    driver.implicitly_wait(10)

    print("Navigating to manifests...")
    driver.find_element(By.XPATH, "//a[@href='/EServices/en/Account']").click()
    driver.find_element(By.XPATH, "//a[contains(@class,'hassub') and contains(.,'Manifests')]").click()
    driver.find_element(By.XPATH, "//a[@href='/EManifest/en/EManifest/manifest']").click()
    driver.find_element(By.XPATH, "//span[@data-bind='text: Name' and text()='Completed']").click()
    wait_for_page_load()

    print("Going to last page...")
    driver.find_element(
        By.XPATH,
        "//a[@data-bind='click: function(){ selectPage(LastPage()); }']"
    ).click()
    wait_for_page_load()

    # ────────────────────────────────────────────────────────────────
    # DUPLICATE CACHE
    # ────────────────────────────────────────────────────────────────
    known_ids = set()
    if not FORCE_RESCRAPE:
        known_ids = pdf_manifest_ids(renamed_dir)
        pdf_count = len(known_ids)
        
        if os.path.exists(existing_file):
            excel_ids = set(pd.read_excel(existing_file)["ManifestID"].astype(str))
            known_ids.update(excel_ids)
            print(f"Known IDs - PDFs: {pdf_count}, Excel: {len(excel_ids)}, Total: {len(known_ids)}")
        else:
            print(f"Known IDs - PDFs: {pdf_count}, Excel: 0, Total: {len(known_ids)}")
    else:
        print("FORCE_RESCRAPE enabled - will scrape all manifests")

    # ────────────────────────────────────────────────────────────────
    # SCRAPER - FIXED to pass index instead of element
    # ────────────────────────────────────────────────────────────────
    records = []

    def scrape_page():
        row_els = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
        print(f"  Found {len(row_els)} rows")
        scraped = 0
        already_exists = 0
        empty_ids = 0
        
        for i in range(len(row_els)):
            try:
                row_els = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
                if i >= len(row_els):
                    break
                    
                row_el = row_els[i]
                cells = table_cells(row_el)
                if len(cells) < 8:
                    continue

                manifest_id = cells[0].text.strip()
                
                # Debug first 3 rows
                if i < 3:
                    print(f"  DEBUG Row {i}: ID='{manifest_id}', InKnown={manifest_id in known_ids}")
                
                if not manifest_id:
                    empty_ids += 1
                    continue
                    
                if manifest_id in known_ids:
                    already_exists += 1
                    continue

                manifest_dt = cells[1].text.strip()
                company = cells[2].text.strip()
                site = cells[3].text.strip()
                status = cells[6].text.strip()

                print(f"  Scraping: {manifest_id}")
                # FIXED: Pass index instead of element
                waste, weight, vehicle = grab_manifest(i, manifest_id, manifest_dt, company, site)

                records.append([
                    manifest_id, manifest_dt, company, site,
                    waste, weight, vehicle, status
                ])
                known_ids.add(manifest_id)
                scraped += 1
                
            except StaleElementReferenceException:
                continue
        
        print(f"  Scraped: {scraped}, Already exists: {already_exists}, Empty: {empty_ids}")

    print(f"Scraping {pages_to_scrape} pages...")
    for page_num in range(pages_to_scrape):
        print(f"Page {page_num + 1}/{pages_to_scrape}")
        scrape_page()
        
        if page_num < pages_to_scrape - 1:
            driver.find_element(
                By.XPATH,
                "//a[@data-bind='click: function(){ selectPage(CurrentPage() - 1); }']"
            ).click()
            wait_for_page_load()

finally:
    driver.quit()
    print("Main driver closed")

# ────────────────────────────────────────────────────────────────
# SYNC: Check PDFs that exist but missing in Excel
# ────────────────────────────────────────────────────────────────
def get_manifest_ids_from_files():
    pdf_files = []
    for root, _, files in os.walk(renamed_dir):
        for f in files:
            if f.lower().endswith(".pdf"):
                parts = f.split("_", 1)
                if len(parts) >= 1:
                    pdf_files.append(parts[0])
    return set(pdf_files)

def get_manifest_ids_from_excel(filepath):
    if os.path.exists(filepath):
        return set(pd.read_excel(filepath)["ManifestID"].astype(str))
    return set()

file_ids = get_manifest_ids_from_files()
excel_ids = get_manifest_ids_from_excel(existing_file)

missing_ids = file_ids - excel_ids
if missing_ids:
    print(f"Found {len(missing_ids)} manifest PDFs missing in Excel. Rebuilding...")

    if os.path.exists(existing_file):
        df_excel = pd.read_excel(existing_file)
    else:
        df_excel = pd.DataFrame(columns=[
            "ManifestID", "Date", "Company Name", "Site Name",
            "Waste Type", "Weight", "Vehicle Number", "Status"
        ])

    # Start new driver for recovery
    driver = webdriver.Chrome(service=Service(chromedriver_path), options=options)
    wait = WebDriverWait(driver, 10)
    
    try:
        print("Logging in for recovery...")
        driver.get("https://elicensing.tadweer.ae/EServices/en/Default/Login")
        driver.find_element(By.NAME, "Username").send_keys("CN-1691794")
        driver.find_element(By.NAME, "Password").send_keys("lqAZtNd")
        driver.find_element(By.NAME, "Submit").click()
        driver.implicitly_wait(10)

        driver.find_element(By.XPATH, "//a[@href='/EServices/en/Account']").click()
        driver.find_element(By.XPATH, "//a[contains(@class,'hassub') and contains(.,'Manifests')]").click()
        driver.find_element(By.XPATH, "//a[@href='/EManifest/en/EManifest/manifest']").click()
        driver.find_element(By.XPATH, "//span[@data-bind='text: Name' and text()='Completed']").click()
        wait_for_page_load()
        driver.find_element(
            By.XPATH,
            "//a[@data-bind='click: function(){ selectPage(LastPage()); }']"
        ).click()
        wait_for_page_load()

        def scan_missing_page(df):
            row_count = len(driver.find_elements(By.CSS_SELECTOR, "table tbody tr"))
            for i in range(row_count):
                try:
                    rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
                    if i >= len(rows):
                        break
                        
                    row = rows[i]
                    cells = table_cells(row)
                    if len(cells) < 8:
                        continue
                        
                    mid = cells[0].text.strip()
                    if not mid or mid not in missing_ids:
                        continue
                        
                    manifest_dt = cells[1].text.strip()
                    company = cells[2].text.strip()
                    site = cells[3].text.strip()
                    status = cells[6].text.strip()

                    print(f"  Recovering: {mid}")
                    # FIXED: Pass index instead of element
                    waste, weight, vehicle = grab_manifest(i, mid, manifest_dt, company, site, download_pdf=False)

                    new_row = pd.DataFrame([[mid, manifest_dt, company, site,
                                            waste, weight, vehicle, status]],
                                        columns=df.columns)

                    df = pd.concat([df, new_row], ignore_index=True)
                    df = df.drop_duplicates(subset=["ManifestID"])
                    df.to_excel(existing_file, index=False)
                    missing_ids.discard(mid)

                except StaleElementReferenceException:
                    continue
            return df

        for page_num in range(pages_to_scrape):
            print(f"Recovery page {page_num + 1}/{pages_to_scrape}")
            df_excel = scan_missing_page(df_excel)
            
            if not missing_ids:
                print("All missing records recovered!")
                break
                
            driver.find_element(
                By.XPATH,
                "//a[@data-bind='click: function(){ selectPage(CurrentPage() - 1); }']"
            ).click()
            wait_for_page_load()

    finally:
        driver.quit()
        print("Recovery driver closed")
else:
    print("All manifest PDFs are already recorded in the Excel sheet.")

# ────────────────────────────────────────────────────────────────
# SAVE
# ────────────────────────────────────────────────────────────────
if records:
    print(f"Saving {len(records)} new records...")
    df_new = pd.DataFrame(records, columns=[
        "ManifestID", "Date", "Company Name", "Site Name",
        "Waste Type", "Weight", "Vehicle Number", "Status"
    ])
    if os.path.exists(existing_file):
        df_final = (
            pd.concat([pd.read_excel(existing_file), df_new], ignore_index=True)
              .drop_duplicates(subset=["ManifestID"])
        )
    else:
        df_final = df_new
    df_final.to_excel(existing_file, index=False)
    print(f"Excel saved with {len(df_final)} total records")

# ────────────────────────────────────────────────────────────────
# ORGANISE PDFs
# ────────────────────────────────────────────────────────────────
print("Organizing PDFs...")
pdf_count = 0
for f in os.listdir(renamed_dir):
    if not f.lower().endswith(".pdf"):
        continue
    parts = f.split("_", 4)
    if len(parts) != 5:
        continue

    mid, d_iso, comp, site, waste_ext = parts
    waste = waste_ext.rsplit(".", 1)[0]

    comp_s  = safe_filename(comp,  MAX_COMP)
    site_s  = safe_filename(site,  MAX_COMP)
    date_s  = safe_filename(d_iso, 10)
    waste_s = safe_filename(waste, MAX_COMP)

    dest = os.path.join(
        renamed_dir,
        comp_s,
        site_s,
        date_s,
        waste_s
    )

    os.makedirs(win_long(dest), exist_ok=True)

    fname_base = f"{safe_filename(mid, 20)}_{date_s}_{safe_filename(comp_s,40)}_{safe_filename(site_s,40)}_{safe_filename(waste_s,40)}"
    fname_base = shorten_with_hash(fname_base, MAX_FILE_BASE)

    src = os.path.join(renamed_dir, f)
    dst = os.path.join(dest, fname_base + ".pdf")

    if len(os.path.abspath(dst)) >= ABS_PATH_SOFT_LIMIT:
        digest = hashlib.sha1(fname_base.encode("utf-8")).hexdigest()[:10]
        fname_base = f"{safe_filename(mid,20)}_{date_s}_{digest}"
        dst = os.path.join(dest, fname_base + ".pdf")

    if not os.path.exists(dst):
        shutil.move(win_long(src), win_long(dst))
        pdf_count += 1

print(f"Organized {pdf_count} PDFs")
print("Process complete!")