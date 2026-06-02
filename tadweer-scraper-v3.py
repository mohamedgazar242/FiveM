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
    ElementNotInteractableException,
)
from selenium.webdriver.common.keys import Keys

# ────────────────────────────────────────────────────────────────
# CONFIG
# ────────────────────────────────────────────────────────────────
chromedriver_path = r"C:\Users\FMM\Desktop\selenium\chromedriver-win64\chromedriver.exe"
download_dir = r"C:\Users\FMM\Downloads"
renamed_dir = r"C:\Users\FMM\Desktop\selenium\Completed_Renamed_November"
pages_to_scrape = 13
existing_file = r"C:\Users\FMM\Desktop\selenium\Completed_Renamed_November\Completed_November.xlsx"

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
options.add_argument("--log-level=3")
options.add_argument("--silent")
options.add_argument("--disable-logging")
options.add_experimental_option('excludeSwitches', ['enable-logging', 'enable-automation'])

prefs = {
    "plugins.always_open_pdf_externally": True,
    "download.default_directory": download_dir,
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "safebrowsing.enabled": True,
}
options.add_experimental_option("prefs", prefs)

service = Service(chromedriver_path)
service.creation_flags = 0x08000000

driver = webdriver.Chrome(service=service, options=options)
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
    time.sleep(0.3)
    driver.execute_script("arguments[0].click();", el)


def safe_click_xpath(xpath, description="element", timeout=10):
    try:
        el = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((By.XPATH, xpath))
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        time.sleep(0.3)
        driver.execute_script("arguments[0].click();", el)
        return True
    except Exception as e:
        print(f"  Cannot click {description}: {type(e).__name__}")
        return False


def wait_for_page_load(timeout=30, post_wait=2):
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading"))
        )
    except TimeoutException:
        pass
    time.sleep(post_wait)


# ────────────────────────────────────────────────────────────────
# MODAL HANDLER
# ────────────────────────────────────────────────────────────────
def grab_manifest(row_el, manifest_id, manifest_date, company, site, download_pdf=True, retries=3):
    for attempt in range(retries):
        try:
            body = driver.find_element(By.TAG_NAME, "body")
            body.send_keys(Keys.ESCAPE)
            time.sleep(0.3)

            toggle = WebDriverWait(row_el, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH, './/a[contains(@class,"dropdown-toggle") and @data-toggle="dropdown"]')
                )
            )
            js_click(toggle)
            time.sleep(0.25)

            view_btn = WebDriverWait(row_el, 10).until(
                EC.presence_of_element_located(
                    (By.XPATH, ".//a[contains(@data-bind,'viewManifest')]")
                )
            )
            js_click(view_btn)
            time.sleep(1)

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
                    (By.XPATH,
                     "/html/body/div[1]/div[2]/div[2]/div/div[5]/div/div/div/div[1]/div[3]/div[2]/div[2]/div[2]/div[1]/div/input")
                )
            )
            vehicle_number = vehicle_input.get_attribute("value").strip()

            iso_date = pd.to_datetime(manifest_date, dayfirst=True, errors='coerce')
            iso_date = iso_date.strftime("%Y-%m-%d") if pd.notnull(iso_date) else "unknown-date"

            if download_pdf:
                before = set(glob.glob(os.path.join(download_dir, "*.pdf")))
                print_btn = driver.find_element(By.ID, "btnPrint")
                js_click(print_btn)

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
                date_s = safe_filename(iso_date, 10)
                waste_s = safe_filename(waste, MAX_COMP)

                dest_folder = os.path.join(renamed_dir, comp_s, site_s, date_s, waste_s)
                os.makedirs(win_long(dest_folder), exist_ok=True)

                fname_base = f"{safe_filename(manifest_id, 20)}_{date_s}_{safe_filename(comp_s,40)}_{safe_filename(site_s,40)}_{safe_filename(waste_s,40)}"
                fname_base = shorten_with_hash(fname_base, MAX_FILE_BASE)

                dst = os.path.join(dest_folder, fname_base + ".pdf")

                if len(os.path.abspath(dst)) >= ABS_PATH_SOFT_LIMIT:
                    digest = hashlib.sha1(fname_base.encode("utf-8")).hexdigest()[:10]
                    fname_base = f"{safe_filename(manifest_id, 20)}_{date_s}_{digest}"
                    dst = os.path.join(dest_folder, fname_base + ".pdf")

                shutil.move(win_long(pdf_path), win_long(dst))
                print(f"    PDF saved: {comp_s}/{site_s}/{date_s}/{waste_s}/{fname_base}.pdf")

            close_btn = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "div.CloseMaifestView"))
            )
            js_click(close_btn)
            time.sleep(0.5)

            try:
                WebDriverWait(driver, 10).until(
                    EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.CloseMaifestView"))
                )
            except TimeoutException:
                body = driver.find_element(By.TAG_NAME, "body")
                body.send_keys(Keys.ESCAPE)

            time.sleep(1)
            return waste, weight, vehicle_number

        except (NoSuchElementException, TimeoutException) as err:
            print(f"  Error on {manifest_id}: {type(err).__name__}")
            if attempt == retries - 1:
                with open("logs.txt", "a", encoding="utf-8") as log:
                    log.write(f"ERROR {manifest_id}: {err!r}\n")
                try:
                    body = driver.find_element(By.TAG_NAME, "body")
                    body.send_keys(Keys.ESCAPE)
                    time.sleep(0.5)
                except:
                    pass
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
# LOGIN & NAVIGATION FUNCTION
# ────────────────────────────────────────────────────────────────
def login_and_navigate():
    print("Logging in...")
    driver.get("https://elicensing.tadweer.ae/EServices/en/Default/Login")
    driver.find_element(By.NAME, "Username").send_keys("CN-1691794")
    driver.find_element(By.NAME, "Password").send_keys("lqAZtNd")
    submit_btn = driver.find_element(By.NAME, "Submit")
    js_click(submit_btn)
    driver.implicitly_wait(10)
    time.sleep(2)

    print("Navigating to manifests...")
    safe_click_xpath("//a[@href='/EServices/en/Account']", "Account link")
    time.sleep(1)
    safe_click_xpath("//a[contains(@class,'hassub') and contains(.,'Manifests')]", "Manifests menu")
    time.sleep(1)
    safe_click_xpath("//a[@href='/EManifest/en/EManifest/manifest']", "Manifest link")
    time.sleep(1)
    safe_click_xpath("//span[@data-bind='text: Name' and text()='Completed']", "Completed tab")
    wait_for_page_load()


def go_to_last_page():
    print("Going to last page...")
    safe_click_xpath("//a[@data-bind='click: function(){ selectPage(LastPage()); }']", "Last page button")
    wait_for_page_load()


# ────────────────────────────────────────────────────────────────
# SEARCH FOR SPECIFIC MANIFEST
# ────────────────────────────────────────────────────────────────
def search_manifest(manifest_id):
    """Search for a specific manifest ID using the search box"""
    try:
        # Look for search input field
        search_input = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.XPATH, "//input[@type='search' or @placeholder='Search' or contains(@class,'search')]"))
        )
        search_input.clear()
        search_input.send_keys(manifest_id)
        search_input.send_keys(Keys.ENTER)
        time.sleep(2)
        return True
    except:
        return False


def clear_search():
    """Clear the search box"""
    try:
        search_input = driver.find_element(By.XPATH, "//input[@type='search' or @placeholder='Search' or contains(@class,'search')]")
        search_input.clear()
        search_input.send_keys(Keys.ENTER)
        time.sleep(1)
    except:
        pass


# ────────────────────────────────────────────────────────────────
# LOGIN & NAVIGATION
# ────────────────────────────────────────────────────────────────
login_and_navigate()
go_to_last_page()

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
# SCRAPER
# ────────────────────────────────────────────────────────────────
records = []


def scrape_page():
    row_els = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
    for i in range(len(row_els)):
        try:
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
    prev_xpath = "//a[@data-bind='click: function(){ selectPage(CurrentPage() - 1); }']"
    if not safe_click_xpath(prev_xpath, "previous page button"):
        print("Could not navigate to previous page - stopping main scrape")
        break
    wait_for_page_load()
    scrape_page()

driver.quit()
print("Main scraping complete")


# ────────────────────────────────────────────────────────────────
# SYNC FUNCTIONS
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


# ────────────────────────────────────────────────────────────────
# VERIFICATION
# ────────────────────────────────────────────────────────────────
print("\n" + "="*60)
print("VERIFICATION: Comparing PDFs vs Excel records")
print("="*60)

file_ids = get_manifest_ids_from_files()
excel_ids = get_manifest_ids_from_excel(existing_file)

pdfs_not_in_excel = file_ids - excel_ids
excel_not_in_pdfs = excel_ids - file_ids

print(f"Total PDFs found: {len(file_ids)}")
print(f"Total Excel records: {len(excel_ids)}")
print(f"PDFs without Excel record: {len(pdfs_not_in_excel)}")
print(f"Excel records without PDF: {len(excel_not_in_pdfs)}")

# ────────────────────────────────────────────────────────────────
# RECOVERY: Extract data from PDF filenames (NO WEB SCRAPING)
# ────────────────────────────────────────────────────────────────
if pdfs_not_in_excel:
    print(f"\nRecovering {len(pdfs_not_in_excel)} manifest records from PDF filenames...")

    if os.path.exists(existing_file):
        df_excel = pd.read_excel(existing_file)
    else:
        df_excel = pd.DataFrame(columns=[
            "ManifestID", "Date", "Company Name", "Site Name",
            "Waste Type", "Weight", "Vehicle Number", "Status"
        ])

    recovered_count = 0

    # Walk through all PDF files and extract info from path/filename
    for root, dirs, files in os.walk(renamed_dir):
        for f in files:
            if not f.lower().endswith(".pdf"):
                continue

            # Extract manifest ID from filename (first part before _)
            parts = f.split("_")
            if len(parts) < 2:
                continue

            manifest_id = parts[0]

            # Skip if not in our missing list
            if manifest_id not in pdfs_not_in_excel:
                continue

            # Skip if already in Excel
            if manifest_id in set(df_excel["ManifestID"].astype(str)):
                continue

            # Extract info from folder structure: renamed_dir/Company/Site/Date/WasteType/file.pdf
            rel_path = os.path.relpath(root, renamed_dir)
            path_parts = rel_path.split(os.sep)

            if len(path_parts) >= 4:
                company = path_parts[0]
                site = path_parts[1]
                date_str = path_parts[2]
                waste_type = path_parts[3]
            else:
                # Try to extract from filename
                company = parts[2] if len(parts) > 2 else ""
                site = parts[3] if len(parts) > 3 else ""
                date_str = parts[1] if len(parts) > 1 else ""
                waste_type = parts[4] if len(parts) > 4 else ""

            # Add to Excel
            new_row = pd.DataFrame([[
                manifest_id,
                date_str,
                company,
                site,
                waste_type,
                "",  # Weight - not available from filename
                "",  # Vehicle Number - not available from filename
                "Completed"  # Status
            ]], columns=df_excel.columns)

            df_excel = pd.concat([df_excel, new_row], ignore_index=True)
            recovered_count += 1
            print(f"  Recovered from filename: {manifest_id}")

    # Remove duplicates and save
    df_excel = df_excel.drop_duplicates(subset=["ManifestID"])
    df_excel.to_excel(existing_file, index=False)
    print(f"\nRecovered {recovered_count} records from PDF filenames.")

    # Check remaining missing
    remaining = pdfs_not_in_excel - set(df_excel["ManifestID"].astype(str))
    if remaining:
        print(f"Still missing {len(remaining)} - will try web search...")

        # Start browser for web search recovery
        service = Service(chromedriver_path)
        service.creation_flags = 0x08000000
        driver = webdriver.Chrome(service=service, options=options)
        wait = WebDriverWait(driver, 10)

        login_and_navigate()

        # Try searching for each missing manifest
        web_recovered = 0
        for mid in list(remaining)[:50]:  # Limit to 50 to avoid too long runtime
            print(f"  Searching for: {mid}")

            if search_manifest(mid):
                time.sleep(2)
                rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")

                for row in rows:
                    try:
                        cells = table_cells(row)
                        if len(cells) < 8:
                            continue

                        found_id = cells[0].text.strip()
                        if found_id == mid:
                            manifest_dt = cells[1].text.strip()
                            company = cells[2].text.strip()
                            site = cells[3].text.strip()
                            status = cells[6].text.strip()

                            print(f"    Found! Extracting data...")
                            waste, weight, vehicle = grab_manifest(row, mid, manifest_dt, company, site, download_pdf=False)

                            if waste or weight or vehicle:
                                new_row = pd.DataFrame([[mid, manifest_dt, company, site,
                                                         waste, weight, vehicle, status]],
                                                       columns=df_excel.columns)
                                df_excel = pd.concat([df_excel, new_row], ignore_index=True)
                                df_excel = df_excel.drop_duplicates(subset=["ManifestID"])
                                df_excel.to_excel(existing_file, index=False)
                                web_recovered += 1
                                print(f"    Saved to Excel!")
                            break
                    except StaleElementReferenceException:
                        continue

                clear_search()

        driver.quit()
        print(f"Recovered {web_recovered} additional records via web search.")

else:
    print("All PDFs have matching Excel records. No recovery needed.")

# ────────────────────────────────────────────────────────────────
# REPORT: Excel records without PDFs
# ────────────────────────────────────────────────────────────────
excel_ids_final = get_manifest_ids_from_excel(existing_file)
file_ids_final = get_manifest_ids_from_files()
excel_not_in_pdfs_final = excel_ids_final - file_ids_final

if excel_not_in_pdfs_final:
    print(f"\nWARNING: {len(excel_not_in_pdfs_final)} Excel records have no PDF file!")
    print("These manifest IDs are in Excel but PDF is missing:")
    for mid in list(excel_not_in_pdfs_final)[:20]:
        print(f"  - {mid}")
    if len(excel_not_in_pdfs_final) > 20:
        print(f"  ... and {len(excel_not_in_pdfs_final) - 20} more")

    with open("missing_pdfs.txt", "w", encoding="utf-8") as f:
        f.write("Manifest IDs with Excel record but no PDF:\n")
        for mid in sorted(excel_not_in_pdfs_final):
            f.write(f"{mid}\n")
    print("Full list saved to: missing_pdfs.txt")

# ────────────────────────────────────────────────────────────────
# SAVE EXCEL (new records from main scraping)
# ────────────────────────────────────────────────────────────────
if records:
    print(f"\nSaving {len(records)} new records to Excel...")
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
# FINAL VERIFICATION
# ────────────────────────────────────────────────────────────────
print("\n" + "="*60)
print("FINAL STATUS")
print("="*60)
final_pdf_count = len(get_manifest_ids_from_files())
final_excel_count = len(get_manifest_ids_from_excel(existing_file))
print(f"Total PDFs: {final_pdf_count}")
print(f"Total Excel records: {final_excel_count}")

if final_pdf_count == final_excel_count:
    print("PDF count matches Excel record count!")
else:
    diff = abs(final_pdf_count - final_excel_count)
    if final_pdf_count > final_excel_count:
        print(f"WARNING: {diff} PDFs still missing from Excel")
    else:
        print(f"WARNING: {diff} Excel records still missing PDFs")

print("\nProcess Finished Successfully!")