import os, re, time, glob, shutil, pandas as pd, hashlib, random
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
pages_to_scrape = 15
existing_file = "Completed_November.xlsx"

# Set to True to ignore existing records and re-scrape everything
FORCE_RESCRAPE = False

os.makedirs(renamed_dir, exist_ok=True)
os.makedirs(download_dir, exist_ok=True)

MAX_COMP = 48
MAX_FILE_BASE = 120
ABS_PATH_SOFT_LIMIT = 240

# ────────────────────────────────────────────────────────────────
# SELENIUM SETUP
# ────────────────────────────────────────────────────────────────
options = Options()
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")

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
    """Uses global driver - matches working code"""
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    try:
        driver.execute_script("arguments[0].click();", el)
    except ElementClickInterceptedException:
        el.click()

def wait_for_page_load(timeout=30, post_wait=2):
    WebDriverWait(driver, timeout).until(
        EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading"))
    )
    time.sleep(post_wait)

# ────────────────────────────────────────────────────────────────
# MODAL HANDLER - Uses row ELEMENT (not index)
# ────────────────────────────────────────────────────────────────
def grab_manifest(row_el, manifest_id, manifest_date, company, site, download_pdf=True, retries=3):
    """
    KEY FIX: Takes row_el (element) not row_index (integer)
    This matches the working code structure
    """
    for attempt in range(retries):
        try:
            body = driver.find_element(By.TAG_NAME, "body")
            body.send_keys(Keys.ESCAPE)

            # FIX: More specific XPath for dropdown toggle
            toggle = WebDriverWait(row_el, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH, './/a[contains(@class,"dropdown-toggle") and @data-toggle="dropdown"]')
                )
            )
            js_click(toggle)
            time.sleep(0.25)

            view_btn = WebDriverWait(row_el, 10).until(
                EC.element_to_be_clickable(
                    (By.XPATH, ".//a[contains(@data-bind,'viewManifest')]")
                )
            )
            js_click(view_btn)

            # Wait for Modal & Extract Data
            table = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH,
                     "/html/body/div[1]/div[2]/div[2]/div/div[5]/div/div/div/"
                     "div[1]/div[3]/div[3]/div[2]/div[5]/table")
                )
            )
            waste = table.find_element(By.XPATH, "./tbody/tr[1]/td[1]").text.strip()
            weight = table.find_element(By.XPATH, "./tbody/tr[1]/td[3]").text.strip()

            # FIX: Use full explicit XPath for vehicle input
            vehicle_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH,
                     "/html/body/div[1]/div[2]/div[2]/div/div[5]/div/div/div/div[1]/div[3]/div[2]/div[2]/div[2]/div[1]/div/input")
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
                if not pdf_path:
                    raise TimeoutException("PDF not downloaded")

                comp_s = safe_filename(company, MAX_COMP)
                site_s = safe_filename(site, MAX_COMP)
                waste_s = safe_filename(waste, MAX_COMP)
                date_s = safe_filename(iso_date, 10)

                stem = f"{manifest_id}_{date_s}_{comp_s}_{site_s}_{waste_s}"
                stem = shorten_with_hash(stem, MAX_FILE_BASE)
                dst = os.path.join(renamed_dir, stem + ".pdf")

                os.makedirs(renamed_dir, exist_ok=True)
                shutil.move(win_long(pdf_path), win_long(dst))
                print(f"    PDF saved: {stem}.pdf")

            # Close Modal
            close_btn = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "div.CloseMaifestView"))
            )
            js_click(close_btn)
            WebDriverWait(driver, 10).until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.CloseMaifestView"))
            )
            time.sleep(1.5)
            return waste, weight, vehicle_number

        except (NoSuchElementException, TimeoutException) as err:
            if attempt == retries - 1:
                with open("logs.txt", "a", encoding="utf-8") as log:
                    log.write(f"ERROR {manifest_id}: {err!r}\n")
                return "", "", ""
            time.sleep(1)
        except StaleElementReferenceException as err:
            print(f"  Stale element on {manifest_id}, attempt {attempt + 1}/{retries}")
            if attempt == retries - 1:
                with open("logs.txt", "a", encoding="utf-8") as log:
                    log.write(f"ERROR {manifest_id}: Stale element after {retries} retries\n")
                return "", "", ""
            time.sleep(2)

# ────────────────────────────────────────────────────────────────
# LOGIN & NAVIGATION
# ────────────────────────────────────────────────────────────────
print("Logging in...")
driver.get("https://elicensing.tadweer.ae/EServices/en/Default/Login")
driver.find_element(By.NAME, "Username").send_keys("CN-1691794")
driver.find_element(By.NAME, "Password").send_keys("lqAZtNd")
driver.find_element(By.NAME, "Submit").click()
driver.implicitly_wait(10)

print("Navigating to manifests...")
# FIX: Use more specific XPaths matching working code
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
    if os.path.exists(existing_file):
        known_ids.update(pd.read_excel(existing_file)["ManifestID"].astype(str))
    print(f"Known IDs: {len(known_ids)}")
else:
    print("FORCE_RESCRAPE enabled - will scrape all manifests")

# ────────────────────────────────────────────────────────────────
# SCRAPER - Uses row ELEMENT approach
# ────────────────────────────────────────────────────────────────
records = []

def scrape_page():
    """KEY FIX: Pass row_el (element) to grab_manifest, not index"""
    row_els = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
    for i in range(len(row_els)):
        try:
            # Re-fetch rows to avoid stale references
            row_els = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
            row_el = row_els[i]
            cells = table_cells(row_el)
            if len(cells) < 8:
                continue

            manifest_id = cells[0].text.strip()
            if not manifest_id:
                continue
            if manifest_id in known_ids:
                continue

            manifest_dt = cells[1].text.strip()
            company = cells[2].text.strip()
            site = cells[3].text.strip()
            status = cells[6].text.strip()

            print(f"  Scraping manifest: {manifest_id}")
            # FIX: Pass row_el (element) not i (index)
            waste, weight, vehicle = grab_manifest(row_el, manifest_id, manifest_dt, company, site)

            records.append([
                manifest_id, manifest_dt, company, site,
                waste, weight, vehicle, status
            ])
            known_ids.add(manifest_id)
        except StaleElementReferenceException:
            continue

print(f"Scraping {pages_to_scrape} pages...")
scrape_page()
for n in range(pages_to_scrape - 1):
    print(f"Page {n + 2}/{pages_to_scrape}")
    driver.find_element(
        By.XPATH,
        "//a[@data-bind='click: function(){ selectPage(CurrentPage() - 1); }']"
    ).click()
    wait_for_page_load()
    scrape_page()

driver.quit()
print("Main scraping complete")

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
        """FIX: Takes df as parameter and returns it - proper scoping"""
        row_count = len(driver.find_elements(By.CSS_SELECTOR, "table tbody tr"))
        for i in range(row_count):
            try:
                rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
                row = rows[i]
                cells = table_cells(row)
                if len(cells) < 8:
                    continue
                mid = cells[0].text.strip()
                if mid not in missing_ids:
                    continue
                manifest_dt = cells[1].text.strip()
                company = cells[2].text.strip()
                site = cells[3].text.strip()
                status = cells[6].text.strip()

                print(f"  Recovering manifest: {mid}")
                # FIX: Pass row (element) not i (index)
                waste, weight, vehicle = grab_manifest(row, mid, manifest_dt, company, site, download_pdf=False)

                new_row = pd.DataFrame([[mid, manifest_dt, company, site,
                                        waste, weight, vehicle, status]],
                                      columns=df.columns)

                df = pd.concat([df, new_row], ignore_index=True)
                df = df.drop_duplicates(subset=["ManifestID"])
                df.to_excel(existing_file, index=False)
                print(f"  Recovered and saved manifest: {mid}")

            except StaleElementReferenceException:
                print("  Skipped a stale row during recovery.")
                continue
        return df

    # Loop through pages for recovery
    for _ in range(pages_to_scrape):
        df_excel = scan_missing_page(df_excel)
        driver.find_element(
            By.XPATH,
            "//a[@data-bind='click: function(){ selectPage(CurrentPage() - 1); }']"
        ).click()
        wait_for_page_load()
        if not (missing_ids - set(df_excel["ManifestID"].astype(str))):
            print("All missing records recovered!")
            break

    driver.quit()
    print("Recovery complete")
else:
    print("All manifest PDFs are already recorded in the Excel sheet.")

# ────────────────────────────────────────────────────────────────
# SAVE
# ────────────────────────────────────────────────────────────────
if records:
    print(f"Saving {len(records)} new records to Excel...")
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
# ORGANISE PDFs INTO FOLDERS
# ────────────────────────────────────────────────────────────────
print("Organizing PDFs into folders...")
pdf_count = 0
for f in os.listdir(renamed_dir):
    if not f.lower().endswith(".pdf"):
        continue
    parts = f.split("_", 4)
    if len(parts) != 5:
        continue

    mid, d_iso, comp, site, waste_ext = parts
    waste = waste_ext.rsplit(".", 1)[0]

    comp_s = safe_filename(comp, MAX_COMP)
    site_s = safe_filename(site, MAX_COMP)
    date_s = safe_filename(d_iso, 10)
    waste_s = safe_filename(waste, MAX_COMP)

    dest = os.path.join(renamed_dir, comp_s, site_s, date_s, waste_s)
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
print("Process Finished Successfully!")
