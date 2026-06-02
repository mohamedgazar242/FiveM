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
pages_to_scrape = 12
existing_file = "Completed_November.xlsx"

# Set to True to ignore existing records and re-scrape everything
FORCE_RESCRAPE = False

os.makedirs(renamed_dir, exist_ok=True)
os.makedirs(download_dir, exist_ok=True)

MAX_COMP = 48
MAX_FILE_BASE = 120
ABS_PATH_SOFT_LIMIT = 240

# ────────────────────────────────────────────────────────────────
# SELENIUM SETUP FUNCTION
# ────────────────────────────────────────────────────────────────
def create_driver():
    options = Options()
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    debug_port = random.randint(9223, 9999)
    options.add_argument(f"--remote-debugging-port={debug_port}")
    
    prefs = {
        "plugins.always_open_pdf_externally": True,
        "download.default_directory": download_dir,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
    }
    options.add_experimental_option("prefs", prefs)
    
    return webdriver.Chrome(service=Service(chromedriver_path), options=options)

# ────────────────────────────────────────────────────────────────
# HELPERS
# ────────────────────────────────────────────────────────────────
def safe_filename(txt, limit=50):
    txt = re.sub(r'[<>:"/\\|?*]', '_', str(txt))
    txt = re.sub(r'\s+', ' ', txt).strip()
    txt = txt.rstrip(' .')
    return txt[:limit] if len(txt) > limit else txt

def shorten_with_hash(s: str, limit: int) -> str:
    if len(s) <= limit: return s
    h = hashlib.sha1(s.encode('utf-8')).hexdigest()[:10]
    keep = max(0, limit - 11)
    return s[:keep] + '_' + h

def win_long(path: str) -> str:
    path = os.path.abspath(path)
    if not path.startswith("\\\\?\\"):
        return f"\\\\?\\{path}"
    return path

def table_cells(row_el):
    return row_el.find_elements(By.TAG_NAME, "td")

def pdf_manifest_ids(root):
    ids = set()
    for _, _, files in os.walk(root):
        ids.update(f.split("_", 1)[0] for f in files if f.lower().endswith(".pdf"))
    return ids

def js_click(driver, el):
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    try:
        driver.execute_script("arguments[0].click();", el)
    except:
        el.click()

def wait_for_page_load(driver, timeout=30, post_wait=2):
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading"))
        )
    except: pass
    time.sleep(post_wait)

# ────────────────────────────────────────────────────────────────
# MODAL HANDLER - Uses row INDEX not element
# ────────────────────────────────────────────────────────────────
def grab_manifest(driver, row_index, manifest_id, manifest_date, company, site, download_pdf=True, retries=3):
    for attempt in range(retries):
        try:
            # Get fresh row element by index
            rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
            if row_index >= len(rows):
                return "", "", ""
            
            row_el = rows[row_index]
            
            body = driver.find_element(By.TAG_NAME, "body")
            body.send_keys(Keys.ESCAPE)
            time.sleep(0.3)

            # Open Dropdown
            toggle = WebDriverWait(row_el, 10).until(
                EC.presence_of_element_located((By.XPATH, './/a[contains(@class,"dropdown-toggle")]'))
            )
            js_click(driver, toggle)
            time.sleep(0.5)

            # Click View Manifest - get fresh row
            rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
            row_el = rows[row_index]
            view_btn = WebDriverWait(row_el, 10).until(
                EC.element_to_be_clickable((By.XPATH, ".//a[contains(@data-bind,'viewManifest')]"))
            )
            js_click(driver, view_btn)

            # Wait for Modal & Extract Data
            table_xpath = "/html/body/div[1]/div[2]/div[2]/div/div[5]/div/div/div/div[1]/div[3]/div[3]/div[2]/div[5]/table"
            table = WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.XPATH, table_xpath)))
            
            waste = table.find_element(By.XPATH, "./tbody/tr[1]/td[1]").text.strip()
            weight = table.find_element(By.XPATH, "./tbody/tr[1]/td[3]").text.strip()

            # Extract Vehicle Number
            vehicle_input = driver.find_element(By.XPATH, "//input[contains(@data-bind, 'VehicleNumber')]")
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
                    comp_s, site_s, waste_s = map(lambda x: safe_filename(x, MAX_COMP), [company, site, waste])
                    stem = f"{manifest_id}_{iso_date}_{comp_s}_{site_s}_{waste_s}"
                    stem = shorten_with_hash(stem, MAX_FILE_BASE)
                    dst = os.path.join(renamed_dir, stem + ".pdf")
                    shutil.move(win_long(pdf_path), win_long(dst))
                    print(f"    PDF saved: {stem}.pdf")

            # Close Modal
            close_btn = driver.find_element(By.CSS_SELECTOR, "div.CloseMaifestView")
            js_click(driver, close_btn)
            time.sleep(2)
            
            # Wait for modal to disappear
            try:
                WebDriverWait(driver, 5).until(
                    EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.CloseMaifestView"))
                )
            except:
                pass
            
            return waste, weight, vehicle_number

        except StaleElementReferenceException as err:
            print(f"  Stale element on {manifest_id}, attempt {attempt + 1}/{retries}")
            if attempt == retries - 1:
                with open("logs.txt", "a", encoding="utf-8") as log: 
                    log.write(f"ERROR {manifest_id}: Stale element after {retries} retries\n")
                return "", "", ""
            time.sleep(2)
        except Exception as err:
            print(f"  Error on {manifest_id}: {str(err)[:80]}")
            if attempt == retries - 1:
                with open("logs.txt", "a", encoding="utf-8") as log: 
                    log.write(f"ERROR {manifest_id}: {err}\n")
                return "", "", ""
            time.sleep(1)

# ────────────────────────────────────────────────────────────────
# MAIN PROCESS
# ────────────────────────────────────────────────────────────────
driver = None
try:
    print("Starting driver...")
    driver = create_driver()
    wait = WebDriverWait(driver, 15)
    
    print("Logging in...")
    driver.get("https://elicensing.tadweer.ae/EServices/en/Default/Login")
    driver.find_element(By.NAME, "Username").send_keys("CN-1691794")
    driver.find_element(By.NAME, "Password").send_keys("lqAZtNd")
    driver.find_element(By.NAME, "Submit").click()

    print("Navigating to manifests...")
    wait.until(EC.element_to_be_clickable((By.XPATH, "//a[@href='/EServices/en/Account']"))).click()
    wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(.,'Manifests')]"))).click()
    wait.until(EC.element_to_be_clickable((By.XPATH, "//a[@href='/EManifest/en/EManifest/manifest']"))).click()
    wait.until(EC.element_to_be_clickable((By.XPATH, "//span[text()='Completed']"))).click()
    wait_for_page_load(driver)

    print("Going to last page...")
    driver.find_element(By.XPATH, "//a[@data-bind='click: function(){ selectPage(LastPage()); }']").click()
    wait_for_page_load(driver)

    known_ids = set()
    if not FORCE_RESCRAPE:
        known_ids = pdf_manifest_ids(renamed_dir)
        excel_count = 0
        if os.path.exists(existing_file):
            excel_ids = set(pd.read_excel(existing_file)["ManifestID"].astype(str))
            excel_count = len(excel_ids)
            known_ids.update(excel_ids)
        
        print(f"Known IDs - PDFs: {len(pdf_manifest_ids(renamed_dir))}, Excel: {excel_count}, Total: {len(known_ids)}")
    else:
        print("FORCE_RESCRAPE enabled - will scrape all manifests")

    records = []
    page_num = 0

    def scrape_current_page():
        rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
        row_count = len(rows)
        print(f"  Found {row_count} rows on page")
        scraped_count = 0
        skipped_count = 0
        already_exists = 0
        
        for i in range(row_count):
            try:
                rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
                if i >= len(rows):
                    break
                    
                cells = table_cells(rows[i])
                
                if page_num == 0 and i < 3:
                    print(f"  DEBUG Row {i}: {len(cells)} cells, ID='{cells[0].text.strip() if cells else 'N/A'}'")
                
                if len(cells) < 8:
                    skipped_count += 1
                    continue
                
                mid = cells[0].text.strip()
                
                if not mid:
                    skipped_count += 1
                    continue
                    
                if mid in known_ids:
                    already_exists += 1
                    continue
                
                print(f"  Scraping manifest: {mid}")
                data = grab_manifest(driver, i, mid, cells[1].text, cells[2].text, cells[3].text)
                records.append([mid, cells[1].text, cells[2].text, cells[3].text, *data, cells[6].text])
                known_ids.add(mid)
                scraped_count += 1
                
            except Exception as e:
                print(f"  Warning - Error on row {i}: {str(e)[:50]}")
                skipped_count += 1
                continue
        
        print(f"  Scraped: {scraped_count}, Already exists: {already_exists}, Skipped: {skipped_count}")

    print(f"Scraping {pages_to_scrape} pages...")
    for page_num in range(pages_to_scrape):
        print(f"Page {page_num + 1}/{pages_to_scrape}")
        scrape_current_page()
        try:
            prev_btn = driver.find_element(By.XPATH, "//a[@data-bind='click: function(){ selectPage(CurrentPage() - 1); }']")
            js_click(driver, prev_btn)
            wait_for_page_load(driver)
        except: 
            print("  No more pages")
            break

except Exception as e:
    print(f"ERROR during main scraping: {e}")
finally:
    if driver:
        driver.quit()
        print("Main driver closed")

# ────────────────────────────────────────────────────────────────
# SYNC / RECOVERY
# ────────────────────────────────────────────────────────────────
file_ids = pdf_manifest_ids(renamed_dir)
excel_ids = set()
if os.path.exists(existing_file):
    excel_ids = set(pd.read_excel(existing_file)["ManifestID"].astype(str))

missing_ids = file_ids - excel_ids
if missing_ids:
    print(f"Found {len(missing_ids)} missing records. Starting recovery...")
    
    if os.path.exists(existing_file):
        df_excel = pd.read_excel(existing_file)
    else:
        df_excel = pd.DataFrame(columns=[
            "ManifestID", "Date", "Company Name", "Site Name",
            "Waste Type", "Weight", "Vehicle Number", "Status"
        ])
    
    driver = None
    try:
        print("Starting recovery driver...")
        driver = create_driver()
        wait = WebDriverWait(driver, 15)
        
        print("Logging in for recovery...")
        driver.get("https://elicensing.tadweer.ae/EServices/en/Default/Login")
        driver.find_element(By.NAME, "Username").send_keys("CN-1691794")
        driver.find_element(By.NAME, "Password").send_keys("lqAZtNd")
        driver.find_element(By.NAME, "Submit").click()
        
        wait.until(EC.element_to_be_clickable((By.XPATH, "//a[@href='/EServices/en/Account']"))).click()
        wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(.,'Manifests')]"))).click()
        wait.until(EC.element_to_be_clickable((By.XPATH, "//a[@href='/EManifest/en/EManifest/manifest']"))).click()
        wait.until(EC.element_to_be_clickable((By.XPATH, "//span[text()='Completed']"))).click()
        wait_for_page_load(driver)
        
        driver.find_element(By.XPATH, "//a[@data-bind='click: function(){ selectPage(LastPage()); }']").click()
        wait_for_page_load(driver)
        
        def scan_missing_page():
            row_count = len(driver.find_elements(By.CSS_SELECTOR, "table tbody tr"))
            for i in range(row_count):
                try:
                    rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
                    cells = table_cells(rows[i])
                    if len(cells) < 8: continue
                    
                    mid = cells[0].text.strip()
                    if not mid or mid not in missing_ids: continue
                    
                    manifest_dt = cells[1].text.strip()
                    company = cells[2].text.strip()
                    site = cells[3].text.strip()
                    status = cells[6].text.strip()
                    
                    print(f"  Recovering manifest: {mid}")
                    waste, weight, vehicle = grab_manifest(driver, i, mid, manifest_dt, company, site, download_pdf=False)
                    
                    new_row = pd.DataFrame([[mid, manifest_dt, company, site, waste, weight, vehicle, status]],
                                          columns=df_excel.columns)
                    df_excel = pd.concat([df_excel, new_row], ignore_index=True)
                    df_excel = df_excel.drop_duplicates(subset=["ManifestID"])
                    df_excel.to_excel(existing_file, index=False)
                    
                    missing_ids.discard(mid)
                    
                except StaleElementReferenceException:
                    continue
                except Exception as e:
                    print(f"  Recovery error on row {i}: {str(e)[:50]}")
                    continue
        
        for page_num in range(pages_to_scrape):
            print(f"Recovery page {page_num + 1}/{pages_to_scrape}")
            scan_missing_page()
            if not missing_ids:
                print("All missing records recovered!")
                break
            try:
                prev_btn = driver.find_element(By.XPATH, "//a[@data-bind='click: function(){ selectPage(CurrentPage() - 1); }']")
                js_click(driver, prev_btn)
                wait_for_page_load(driver)
            except: break
    
    except Exception as e:
        print(f"ERROR during recovery: {e}")
    finally:
        if driver:
            driver.quit()
            print("Recovery driver closed")
else:
    print("No missing records to recover")

# ────────────────────────────────────────────────────────────────
# SAVE EXCEL
# ────────────────────────────────────────────────────────────────
if records:
    print(f"Saving {len(records)} new records to Excel...")
    df_new = pd.DataFrame(records, columns=["ManifestID", "Date", "Company Name", "Site Name", "Waste Type", "Weight", "Vehicle Number", "Status"])
    if os.path.exists(existing_file):
        df_old = pd.read_excel(existing_file)
        df_final = pd.concat([df_old, df_new]).drop_duplicates(subset=["ManifestID"])
    else:
        df_final = df_new
    df_final.to_excel(existing_file, index=False)
    print(f"Excel saved with {len(df_final)} total records")

# ────────────────────────────────────────────────────────────────
# ORGANIZE PDFs INTO FOLDERS
# ────────────────────────────────────────────────────────────────
print("Organizing PDFs into folders...")
pdf_count = 0
for f in os.listdir(renamed_dir):
    if not f.lower().endswith(".pdf") or "_" not in f: continue
    parts = f.split("_", 4)
    if len(parts) < 5: continue
    
    mid, d_iso, comp, site, rest = parts
    waste = rest.rsplit(".", 1)[0]

    comp_s, site_s, date_s, waste_s = [safe_filename(x, MAX_COMP) for x in [comp, site, d_iso, waste]]
    
    dest_folder = os.path.join(renamed_dir, comp_s, site_s, date_s, waste_s)
    os.makedirs(win_long(dest_folder), exist_ok=True)

    fname = shorten_with_hash(f.rsplit(".", 1)[0], MAX_FILE_BASE) + ".pdf"
    src = os.path.join(renamed_dir, f)
    dst = os.path.join(dest_folder, fname)
    
    if len(os.path.abspath(dst)) >= ABS_PATH_SOFT_LIMIT:
        digest = hashlib.sha1(fname.encode("utf-8")).hexdigest()[:10]
        fname = f"{safe_filename(mid,20)}_{date_s}_{digest}.pdf"
        dst = os.path.join(dest_folder, fname)
    
    if not os.path.exists(dst):
        shutil.move(win_long(src), win_long(dst))
        pdf_count += 1

print(f"Organized {pdf_count} PDFs")
print("Process Finished Successfully!")