

############################################################################################################################################################











'''# Prompt the user to input the LOCATION
user_input = input("Type the LOCATION: ")

# Wait for the search field to be present and enter the LOCATION
search_box = WebDriverWait(driver, 10).until(
    EC.presence_of_element_located((By.XPATH, "//input[@placeholder='Contract Title , Transporter Name']"))
)
search_box.send_keys(user_input)

# Locate all matching divs
buttons = driver.find_elements(By.CSS_SELECTOR, "div.col-md-2.manifest_con_box")

for button in buttons:
    # You can match against the title attribute:
    title_attr = button.get_attribute("title")

    # Or match against the text content in <h4>, for example:
    # text_content = button.find_element(By.TAG_NAME, "h4").text

    # Do a case-insensitive partial match
    if user_input.lower() in title_attr.lower():
        button.click()
        break'''


'''# Wait for the results to appear and click the matching site
site_option = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, f"//div[contains(@class, 'manifest_con_box') and contains(@title, '{user_input5}')]"))
)
site_option.click()'''


'''# Wait for the second "Manifests" button to appear
driver.implicitly_wait(10)  # Adjust wait time if needed

# Find and click the second "Manifests" button
second_manifests_button = driver.find_element(By.XPATH, "//a[@href='/EManifest/en/EManifest/manifest']")
second_manifests_button.click()'''




'''# Wait for the "Delivered" button to be present
delivered_button = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, "//span[@data-bind='text: Name' and text()='Delivered']"))
)
# Click the "Delivered" button
delivered_button.click()'''


'''# Click the "Pending Approval" button
pending_approval_button = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, "//span[@data-bind='text: Name' and text()='Pending Approval']"))
)
pending_approval_button.click()
print("Clicked 'Pending Approval' button.")'''



'''# Click the "Completed" button
# Wait for the "Completed" button to be present and clickable
completed_button = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, "//span[@data-bind='text: Name' and text()='Completed']"))
)
# Click the "Completed" button
completed_button.click()'''



'''# Click the "Collected" button
collected_button = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, "//span[@data-bind='text: Name' and text()='Collected']"))
)
collected_button.click()
print("Clicked 'Collected' button.")'''





'''# Click on the "New" badge
new_badge = driver.find_element(By.XPATH, "//span[@data-bind='text: Counts, css: ColorClass' and contains(@class, 'bg-dark_green')]")
new_badge.click()'''



'''# Step 2: Prompt the User to Enter the COMPANY
company_name = input("Enter the COMPANY: ")
wait = WebDriverWait(driver, 10)
# Step 3: Locate the Input Field and Enter the COMPANY
producer_name_input = wait.until(
        EC.element_to_be_clickable((By.CSS_SELECTOR, "input[data-bind='value: ProducerName']"))
    )
producer_name_input.clear()  # Clear any existing text
producer_name_input.send_keys(company_name)  # Enter the COMPANY
print(f"Entered COMPANY: {company_name}")


search_button = wait.until(
        EC.element_to_be_clickable((By.CLASS_NAME, "fa-search"))
    )
search_button.click()'''


'''# Helper function to map color + image path to a label
def map_waste_type(style_attr, img_src):
    match = re.search(r"rgb\((\d+),\s*(\d+),\s*(\d+)\)", style_attr)
    if match:
        r, g, b = map(int, match.groups())
        if (r, g, b) == (150, 75, 0):
            return "Food Waste"
        elif (r, g, b) == (7, 7, 7):
            return "inert waste"
        elif (r, g, b) == (0, 143, 57):
            # Differentiate based on image source
            if "39.png" in img_src:
                return "Concrete waste"
            elif "33.png" in img_src:
                return "Wood Waste"
            elif "31.png" in img_src:
                return "Plastic Waste"
            elif "28.png" in img_src:
                return "Cardboard/Carton Waste"
            elif "75.png" in img_src:
                return "Paper Waste"
    return ""

# Initialize the driver (example for Chrome; adjust as needed)
# driver = webdriver.Chrome()

wait = WebDriverWait(driver, 10)

def extract_table_data():
    # Wait for table to appear
    wait.until(EC.presence_of_element_located((By.ID, "tblManifests")))
    table_element = driver.find_element(By.ID, "tblManifests")
    table_html = table_element.get_attribute("outerHTML")

    soup = BeautifulSoup(table_html, "html.parser")
    table = soup.find("table", {"id": "tblManifests"})

    page_data = []
    rows = table.find_all("tr")
    
    for row in rows:
        cells = row.find_all("td")
        if not cells:
            continue
        
        row_data = []
        for i, cell in enumerate(cells):
            # For the 5th column, extract color and map to waste type
            if i == 4:
                div_element = cell.find("div", class_="box_elements")
                img_element = cell.find("img")
                if div_element and img_element:
                    style_attr = div_element.get("style", "")
                    img_src = img_element.get("src", "")
                    waste_label = map_waste_type(style_attr, img_src)
                    row_data.append(waste_label)
                else:
                    row_data.append("")
            else:
                row_data.append(cell.get_text(strip=True))
        page_data.append(row_data)
    return page_data

all_data = []

# Loop through pages until "Next" is no longer available
while True:
    # 1. Extract table data from the current page
    current_page_data = extract_table_data()
    all_data.extend(current_page_data)
    
    # 2. Wait for the loading overlay to disappear
    wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading")))
    
    # 3. Attempt to find and click the "Next" button
    try:
        next_button = driver.find_element(By.XPATH, "//a[contains(@data-bind, 'selectPage(CurrentPage() + 1)')]")
        next_button.click()
        time.sleep(1)
    except NoSuchElementException:
        break  # No more pages

# 4. Once finished, save all gathered data to Excel
df = pd.DataFrame(all_data)
df.to_excel("manifests_table444.xlsx", index=False)

# driver.quit()'''



'''# Prompt the user to input the manifest number
manifest_number = input("Type the manifest number: ")


# Enter the manifest number in the input field
manifest_input = driver.find_element(By.XPATH, "//input[@type='number' and @data-bind='value: ManifestID']")
manifest_input.clear()  # Clear any pre-filled value
manifest_input.send_keys(manifest_number)'''




'''# Wait for the overlay to disappear
WebDriverWait(driver, 10).until(
    EC.invisibility_of_element((By.CLASS_NAME, "overlay_loading"))
)

# Re-locate the ellipsis button
ellipsis_button = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, "//a[@id='actionbar']/i[contains(@class, 'fa-ellipsis-v')]"))
)

ellipsis_button.click()


# Wait for the "Assign Vehicle" button to appear
assign_vehicle_button = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, "//a[@data-bind='click: $root.assignVehicle']"))
)

# Click on the "Assign Vehicle" button
assign_vehicle_button.click()'''





import os
import time
import datetime
import pandas as pd

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, TimeoutException

###############################################################################
# Minimal list of companies for example
###############################################################################
# --------------------------------------------
# 1) Setup your list of companies
# --------------------------------------------
companies = [
    {"name": "Five M Waste",                  "username": "CN-1691794",         "password": "6nVWsPz"},
    {"name": "Think Green",                   "username": "CN-1753555",         "password": "2HP6FXA"},
    {"name": "Al Vuosh General Transport",     "username": "CN-1100293",         "password": "qspo3dm"},

    {"name": "ACC",                             "username": "MediaZone190908",    "password": "DayqOb2"},

    {"name": "ARCH GROUP",                    "username": "CN-1001517",         "password": "KQQzLSm"},
    {"name": "ADCE",                          "username": "CN-1025533",         "password": "03IoJ8M"},
    {"name": "Airtec",                        "username": "CN-1024184",         "password": "AwgxnbT"},
    {"name": "Al Diyar",                      "username": "IN-1002252",         "password": "F0S0Hgr"},
    {"name": "Al Fada Cont. & General  Maint","username": "CN-1022844",         "password": "6743939@Aldiyar"},
    {"name": "Al Falah Readymix",             "username": "CN-1017816",         "password": "8A7b67r"},
    {"name": "Al Falah Security",             "username": "545",                "password": "HwXFr4O"},
    {"name": "Al Ruwais",                     "username": "CN-1176327",         "password": "    Afsc#2553"},
    {"name": "Al Ruwais Ind. Gases-Airtec",   "username": "CN-1857475",         "password": "gXpDgmG"},
    {"name": "Arabtec",                       "username": "IN-1002252",         "password": "F0S0Hgr"},
    {"name": "Al Falaki",                     "username": "Farooque",           "password": "oMhyyQL"},

    {"name": "Al Kayyat (Gulf General Contracting)",         "username": "CN-1049724",          "password": "4WnWUJ3"},
    {"name": "ALMAJD ALDAWLYA CONTRACTING & GENERAL MAINTENANCE", "username": "CN-2395400", "password": "Rsesklx"},
    {"name": "Al Mansouri",                   "username": "CN-1017672",         "password": "1234567"},
    {"name": "Al Mihri Contracting",          "username": "CN-1029857",         "password": "rTVznew"},
    {"name": "Al Gurum",                      "username": "CN-1018102",         "password": "PoVf3Qo"},
    {"name": "Al Jazira",                     "username": "IN-1000814",         "password": "bWe7Y0T"},
    {"name": "Ali & Sons Yas Island",         "username": "2021",               "password": "2dVYAKU"},
    {"name": "Al Rawafid Adnoc",              "username": "kizad",              "password": "fzHowlc"},
    {"name": "Al Ruban (UAE Pass)",           "username": "CN-1102306",         "password": "ZD4DxNE"},
    {"name": "Al Ruba (New)",                 "username": "971505700126",       "password": "mUoEEQ9"},
    {"name": "Al Ruba (Old)",                 "username": "alruba.cont@gmail.com","password": "AH0509069104"},
    {"name": "Al Shafar (Al Bateen)",         "username": "CN-1022314",         "password": "tyMTZhx"},
    {"name": "Al Qudra",                      "username": "CN-1055975",         "password": "vh1udFp"},
    {"name": "Al Qamt Gen Cont",              "username": "CN-1080818",         "password": "Mmvwkwk"},
    {"name": "Ali & Sons Al Bateen/Saadiyat /Emal", "username": "CN-2073525",   "password": "mjpSpYt"},

    {"name": "A and M International",         "username": "Bateen",             "password": "6s8H0t2"},
    {"name": "Aertssen",                      "username": "Emal",               "password": "eNzYuxp"},
    {"name": "Amana",                         "username": "CN-1413055",         "password": "gfOVjjN"},
    {"name": "Amilab",                        "username": "CN-1036181-2",       "password": "FjtElJT"},
    {"name": "Al Naseer",                     "username": "557",                "password": "eyqtxuB"},
    {"name": "Al Nasr Contracting Dubai",     "username": "CN-1174808",         "password": "DxDbwWJ"},
    {"name": "Al Siamsimi",                   "username": "CN-1027618",         "password": "GD1x4pF"},
    {"name": "Al Ajyal",                      "username": "CN-1038267",         "password": "UOfiNtJ"},
    {"name": "ADSB/KHIDMAH",                  "username": "CN-1142530",         "password": "1BDCGtS"},
    {"name": "Al Ghurair",                    "username": "553",                "password": "Thx7np9"},
    {"name": "Al Qoodorat",                   "username": "IN-1001248",         "password": "MXDdB26"},
    {"name": "Al Bhadder Al Modea",           "username": "CN-1127084-2",       "password": "ASEnmee"},
    {"name": "Al Jawhara Al Cobra",           "username": "CN-1216636",         "password": "shr0554295257@gmail.com"},
    {"name": "ASGC (Abu Dhabi only)",         "username": "shr0566111275@gmail.com", "password": "tyMTZhx"},
    {"name": "Al Farwaniya (Reem Mall)",      "username": "CN-1055975",         "password": "ReemMall@2022"},
    {"name": "Al Reem Hospico",               "username": "48289_784195825973704","password": "QXyUPXL"},
    {"name": "AL RAHBAH",                     "username": "CN-1109138",         "password": "G1VPWC9"},
    {"name": "Al Sweidi and Shams",           "username": "G.P.G.C",            "password": "Ahmed@123"},
    {"name": "Ahmed Naser Alnuami",           "username": "CN-1017731",         "password": "Sabaaljasmi1234@"},

    {"name": "APCC SSQ 2136",                 "username": "sabaa03_aljasmi",    "password": "cMdiRPe"},
    {"name": "Bauer",                         "username": "CN-1268242",         "password": "xxmL5vG"},
    {"name": "Bin Hafeez",                    "username": "CN-1021849",         "password": "yXbh52w"},
    {"name": "Bright Accord",                 "username": "CN-1904538",         "password": "blossom@2012"},
    {"name": "Blossom Art",                   "username": "CN-1370715",         "password": "OTk7CG3"},
    {"name": "BURJ ALLAITH GENERAL CONTRACTING - SOLE PROPRIETORSHIP L.L.C", "username": "CN-1069844", "password": "aPsckrC"},
    {"name": "Bloom Scape",                   "username": "CN-1191243",         "password": "MPeTxbw"},
    {"name": "Bunian Al Majed Contracting EST","username": "CN-1030254",        "password": "dqjvmxC"},
    {"name": "BMS Contracting",               "username": "CN-1276126",         "password": "uqUBB4n"},
    {"name": "Brava Casa (Wrong user)",       "username": "CN-1178460",         "password": "wSoSevq"},
    {"name": "Catic (Al Bateen)",             "username": "CN-1001284",         "password": "7rwxsmU"},
    {"name": "Crown Emirates",                "username": "CN-1141764",         "password": "pqzbMbE"},
    {"name": "CIC",                           "username": "1547",               "password": "whGx0nq"},
    {"name": "Cityscape",                     "username": "CN-1073763",         "password": "PEQAobj"},
    {"name": "Chemipaint",                    "username": "1253",               "password": "oFP1kdJ"},
    {"name": "Coastal Line",                  "username": "CN-1148021",         "password": " "},
    {"name": "Copri",                         "username": "CN-1028672",         "password": "fCk8jCZ"},
    {"name": "Cure Medical Supplies",         "username": "CN-1063320",         "password": "9WDVkdT"},
    {"name": "Danat Al Emarat Hospital(Eastern inter,)", "username": "CN-1020621", "password": "DAR323433"},
    {"name": "DAR AL-KHALEEJ GENERAL CONTRACTING.", "username": "cn-1024048",   "password": "iLh68tv"},
    {"name": "Diamond Island General Contracting",  "username": "CN-1034860",   "password": "Dcc@6671100"},
    {"name": "DCC ( Distinct Gen. cont.)",    "username": "Distinct",           "password": "Dutch#2023"},
    {"name": "Dutch Foundation",              "username": "CN1037356",         "password": "1vcC98j"},
    {"name": "Dorat Al Bonian",               "username": "CN-2457261",         "password": "Dogma@1234"},
    {"name": "Dogma",                         "username": "CN-2531076",         "password": "c8KWuYP"},
    {"name": "Delta Design",                  "username": "CN-1021016",         "password": "2yYDs5N"},
    {"name": "CEC",                           "username": "DAD6",               "password": "Cecc!2022"},
    {"name": "ECC Abu Dhabi",                 "username": "CN-1021016",         "password": "8mBKFpf"},
    {"name": "ECC Tala Board",                "username": "CN-2329987",         "password": "6UHWrtJ"},
    {"name": "EGYCO",                         "username": "CN-1027906",         "password": "4ZuU2NI"},
    {"name": "EMCC",                          "username": "CN-1143783",         "password": "qkRBlel"},
    {"name": "ESCORT GENERAL CONTRACTING",    "username": "822",                "password": "ODv86vX"},
    {"name": "Emirates Filamet",             "username": "1115",               "password": "expressfm"},
    {"name": "EnviroTec",                     "username": "CN-1259608",         "password": "565618118"},
    {"name": "Express Fascility Management",  "username": "UAE PASS ( 784198228415356)", "password": "0503091321"},
    {"name": "Enervo",                        "username": "CN-1696360",         "password": "2KpMFcL"},
    {"name": "Flatiron",                      "username": "CN-1175771",         "password": "rB0EGrC"},
    {"name": "Future Builders",               "username": "FloorExpo",          "password": "NqhUrUR"},
    {"name": "FloorExpo",                     "username": "force10uaellc",      "password": "ketediune14"},
    {"name": "Force 10 Al Mushrif",           "username": "Joana Boja",         "password": "hW2IXSC"},
    {"name": "Ghantoot All Sites",            "username": "ADNOC Business Center", "password": "WFYNd5G"},

    {"name": "GPC (IMCC)",                    "username": "CN-1021463",         "password": "7bIMAGy"},
    {"name": "GSME",                          "username": "CN-1023892",         "password": "LQwMOPi "},
    {"name": "GISCO",                         "username": "562",                "password": "giscoqhse"},
    {"name": "Goldenline Kizad",             "username": "CN-1002038",         "password": "G1vPWC9"},
    {"name": "Grant Platform",                "username": "G.P.G.C",            "password": "1WF3C92"},
    {"name": "Gravity Al Shahama",            "username": "CN-1528867",         "password": "FoFX5CH"},
    {"name": "GranKraft Company",             "username": "784196659029217      (UAE PASS)", "password": "16pWqak"},
    {"name": "Glory Construction",            "username": "GLORY CONSTRUCTION ", "password": "GBH@tadweer2024"},
    {"name": "GHB",                           "username": "CN-2396061",         "password": "jMKKgbZ"},
    {"name": "Hashim",                        "username": "CN-2396061",         "password": "LDWm5B5"},
    {"name": "Hilong",                        "username": "CN-1014098",         "password": "2ay2pSj"},
    {"name": "Hospitality",                   "username": "1077",               "password": "9waSmGi"},
    {"name": "H2 Global",                     "username": "HOSPITALITY",        "password": "ketediune14"},
    {"name": "House Vision",                  "username": "CN-1547998",         "password": "Itinera@123456"},
    {"name": "Itinera Reem Mall",             "username": "Joana Boja",         "password": "Jazalecad%2745"},
    {"name": "Itinera Agility",               "username": "CN-2011906",         "password": "K2E0QXO"},
    {"name": "Jazal",                         "username": "CN-1152745",         "password": "jziGWK2"},
    {"name": "Jotun Paint",                   "username": "IN-000311",          "password": "eEprqj9"},
    {"name": "Jedan",                         "username": "CN-1176419",         "password": "JuKXHJG"},
    {"name": "Keller",                        "username": "Rajkiran Rao",       "password": "Larsen@2019"},
    {"name": "Kharafi-ABJ ( Emarat Aloula)",  "username": "CN-1023823",         "password": "lamizon"},
    {"name": "Larsen & Turbo",                "username": "CN-1001544",         "password": "lUXURY@2022"},
    {"name": "Lamizon",                       "username": "alaagamal9795@gmail.com","password": "M1NJ6In"},
    {"name": "Luxury",                        "username": "info@lpb.ae",        "password": "Smgc@106"},
    {"name": "Malaih Investment",             "username": "CN-1023955",         "password": "dqjvmxC"},
    {"name": "Modular",                       "username": "CN-1200581",         "password": "nfpm12345"},
    {"name": "M4",                            "username": "CN-1276126",         "password": "Nigm@ncc"},
    {"name": "National Food",                 "username": "nfpmuser",           "password": "SQ9ZuhH"},
    {"name": "National Innovative",           "username": "CN-1238266",         "password": "naz70806"},
    {"name": "National Bags",                 "username": "1249",               "password": "uaqbxBi"},
    {"name": "NPC",                           "username": "CN-1037404",         "password": "zoUpUh0"},
    {"name": "Nazim",                         "username": "CN-2241098",         "password": "jDdGPC5"},
    {"name": "Omeir",                         "username": "CN-1989987",         "password": "dSN6Brh"},
    {"name": "Ore Design",                    "username": "CN-1340528",         "password": "2HQ9vsG"},
    {"name": "Oceanus",                       "username": "CN-1718953",         "password": "132ikSB"},
    {"name": "Perfect Builder",               "username": "M36 - Storekeeper",  "password": "fdFGsgM"},
    {"name": "Pivot PMV",                     "username": "P147 Mamsha",        "password": "ppgc2021"},
    {"name": "Pivot Saadiyat (SPS Mamsha)",   "username": "Pillars general contracting", "password": "pcp@A18022010"},
    {"name": "Pillars General",               "username": "CN-1178247",         "password": "Probuild@12345"},
    {"name": "Plus Palace Group",             "username": "CN-1180125",         "password": "lxeKbeP"},
    {"name": "PCP Admin",                     "username": "Probuild123",        "password": "p3rP87n"},
    {"name": "Pro Build",                     "username": "CN-1667868",         "password": "Mabani2020@"},
    {"name": "Quality Constraction",          "username": "CN-1847077",         "password": "KhXNA0r"},
    {"name": "Primo Gen Cont",                "username": "mabani",             "password": "1234567"},
    {"name": "Rapid Building",                "username": "CN-1080308",         "password": "Ehnxzj2"},
    {"name": "Rama Real Estate",              "username": "CN-1021267",         "password": "yliGo68"},
    {"name": "Raslan",                        "username": "CN-1041454",         "password": "aEU4r9i"},
    {"name": "Royal International",           "username": "CN-1001521",         "password": "chief@1"},
    {"name": "Schlumberger",                  "username": "CN-1041454",         "password": "wMBbpZl"},
    {"name": "Royal International Construction (New2023)", "username": "CN-1245034", "password": "upX2NhT"},
    {"name": "Secure Engineering",            "username": "CN-1029103",         "password": "503336933"},
    {"name": "Seapal Shabiya",                "username": "CN-1080201",         "password": "SccB97Tadweer"},
    {"name": "Shapoorji Saadiyat Abu Dhabi",  "username": "EID 78419890761821", "password": "vym2SfO"},
    {"name": "Smart oil",                     "username": "CN-1018568",         "password": "BUePVz8"},
    {"name": "Silver Coast",                  "username": "khalfanbin06@gmail.com","password": "Super123"},
    {"name": "Special German",                "username": "IN-1000470",         "password": "pynn6oH"},
    {"name": "Styrene",                       "username": "Use emirates ID (no skip) only manifest (pin code:12345)", "password": "Next"},
    {"name": "Speed Up General Contracting",  "username": "1367",               "password": "TARGETLLC960"},
    {"name": "Super Cement",                  "username": "IN-2003029",         "password": "ayCSh4i"},
    {"name": "Tam Perfume",                   "username": "IN-1002271",         "password": "uLMgLbR"},
    {"name": "Talex",                         "username": "CN-1014394",         "password": "Tiger@123"},
    {"name": "Target CAP",                    "username": "CN-1196135",         "password": "i7crK5h"},
    {"name": "Teejan Park/Eclipse/Khalifa A/Al Raha", "username": "CN-1191575", "password": "A9RHb6X"},
    {"name": "Teejan Centroid",               "username": "Tiger contracting",  "password": "MwzQhca"},
    {"name": "Tiger Company",                 "username": "508232076 (tru phone)", "password": "lVvSCBX"},
    {"name": "Three D Arch Contracting Company LLC", "username": "CN-1439555", "password": "twR7zzk"},
    {"name": "Telal",                         "username": "2186",               "password": "MwoGGcL"},
    {"name": "Testori",                       "username": "IGG",                "password": "mjAjNfG"},
    {"name": "Trojan-",                       "username": "595",                "password": "Wgk4Ba3"},
    {"name": "Vallourec",                     "username": "CN-1175446",         "password": "8yeNRiF"},
    {"name": "Wates",                         "username": "CN-1020621",         "password": "NJvW5RD"},
    {"name": "Wates Dalma (eastern intern.)", "username": "1523",               "password": "Dogma@1234"},
    {"name": "White Aluminium Extrusion",     "username": "836",                "password": "Akf7igt"},
    {"name": "White M13",                     "username": "s.sreedharan@igjv.ae","password": "XZRzA9F"},
    {"name": "Ghantoot Joana",                "username": "CN-1143987",         "password": ""},
    {"name": "Walk Through  Gen. Cont.",      "username": "CN-2531076",         "password": ""},
    {"name": "Dogma",                         "username": "CN-1412247",         "password": ""},
    {"name": "ZUBLIN",                        "username": "CN-1001544",         "password": ""},
    {"name": "LARSEN & TURBO NEW",            "username": "CN-1001544",         "password": ""}
]


def find_company_by_similarity(excel_company_name: str):
    """
    Searches 'companies' for an entry whose 'name' contains 
    the given excel_company_name (case-insensitive).
    Returns the first matching dict or None if no match.
    """
    needle = excel_company_name.lower()
    for c in companies:
        if needle in c["name"].lower():
            return c
    return None

###############################################################################
# Load Excel, group by "COMPANY"
###############################################################################
excel_file_path = r"C:\Users\fivem\Documents\selenium\Book2.xlsx"
if not os.path.exists(excel_file_path):
    print(f"Excel file {excel_file_path} not found. Exiting...")
    exit()

df = pd.read_excel(excel_file_path)

# Ensure we have a "DONE" column to mark "Requested"
if "DONE" not in df.columns:
    df["DONE"] = ""

# Check that "COMPANY" column exists
if "COMPANY" not in df.columns:
    print("No 'COMPANY' column in the Excel. Exiting...")
    exit()

grouped = df.groupby("COMPANY")  # Group rows by the "COMPANY" column

###############################################################################
# Main Loop Over Each Distinct Company in the Excel
###############################################################################
# We'll keep one browser session open for *all rows* belonging to that company
###############################################################################
# and only close after finishing that company's rows.
###############################################################################

all_browsers = []  # Just to keep references if needed; or you can remove

for company_key, group_df in grouped:
    excel_company_name = str(company_key).strip()
    matching_company = find_company_by_similarity(excel_company_name)

    # If no partial match found, mark rows as "NoMatch"
    if not matching_company:
        print(f"\nNo matching credentials found for '{excel_company_name}'.")
        for idx in group_df.index:
            df.at[idx, "DONE"] = "NoMatch"
        continue

    comp_username = matching_company["username"]
    comp_password = matching_company["password"]
    print(f"\nCompany group => '{excel_company_name}' matched with '{matching_company['name']}'")

    # Set up Selenium (one browser per distinct company group)
    chromedriver_path = r"C:\Users\marwa\Documents\Selenium\chromedriver.exe"
    service = Service(chromedriver_path)
    driver = webdriver.Chrome(service=service)
    all_browsers.append(driver)  # optional

    driver.get("https://elicensing.tadweer.ae/EServices/en/Default/Login")
    driver.implicitly_wait(10)
    wait = WebDriverWait(driver, 10)

    try:
        # Login
        driver.find_element(By.NAME, "Username").send_keys(comp_username)
        driver.find_element(By.NAME, "Password").send_keys(comp_password)
        driver.find_element(By.NAME, "Submit").click()
        print("Logged in successfully.")

        # Navigate: Bolisaty -> Manifests -> Collection Requests
        bolisaty_button = driver.find_element(By.XPATH, "//a[@href='/EServices/en/Account']")
        bolisaty_button.click()

        first_manifests_button = driver.find_element(
            By.XPATH, "//a[contains(@class, 'hassub') and contains(., 'Manifests')]"
        )
        first_manifests_button.click()

        collection_request_button = wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, "//a[@href='/EManifest/en/EManifest/manifest?colReq=True']/span[text()='Collection Requests']")
            )
        )
        collection_request_button.click()
        print("Navigated to 'Collection Requests'.")
    except (NoSuchElementException, TimeoutException) as e:
        print(f"Error logging in or navigating for '{excel_company_name}': {e}")
        # Mark rows as error for this company
        for idx in group_df.index:
            df.at[idx, "DONE"] = "Error"
        continue

    # -------------------------------------------------------------------------
    # 2) For Each Row in This Company Group, Press "Add Collection Request"
    # -------------------------------------------------------------------------
    for idx, row_data in group_df.iterrows():
        if df.at[idx, "DONE"] in ["Requested", "NoMatch", "Error"]:
            continue  # skip already-handled or error rows

        print(f"\nProcessing row index {idx} for company '{excel_company_name}'...")

        try:
            # (A) Click "Add Collection Request"
            add_collection_request_button = wait.until(
                EC.element_to_be_clickable(
                    (By.XPATH, "//a[@href='/EManifest/en/EManifest/manifest/Add' and text()='Add Collection Request']")
                )
            )
            add_collection_request_button.click()
            print("Clicked 'Add Collection Request'.")
            time.sleep(1)

            # --------------
            # (B) Gather Excel Row Data
            # --------------
            location_str = str(row_data.get("LOCATION", "")).strip().lower()
            waste_type_str = str(row_data.get("Waste Type", "")).strip().lower()
            weight_value = row_data.get("Weight", "")
            landfill_value = str(row_data.get("Landfill", "")).strip().lower()
            occurrence_value = str(row_data.get("Occurrence", "")).strip().lower()
            trips_per_day = row_data.get("Trips Per Day", 1)

            # (C) Partial-match site by "location_str"
            elements = driver.find_elements(By.CSS_SELECTOR, "div.col-md-2.manifest_con_box")
            selected_elem = None
            for elem in elements:
                title_value = elem.get_attribute("title")
                if title_value and location_str in title_value.lower():
                    selected_elem = elem
                    break

            if selected_elem:
                selected_elem.click()
                print(f"Selected site matching partial: {location_str}")
            else:
                print(f"No partial match for location '{location_str}'. Marking row {idx} as 'NoSite'.")
                df.at[idx, "DONE"] = "NoSite"
                continue

            # (D) Next button
            next_btn = driver.find_element(
                By.CSS_SELECTOR,
                "a.btn.btn-success.btn-lg.pull-right.ManifestNext.contract_next[data-bind='click: Next']"
            )
            next_btn.click()

            wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading")))

            # (E) Waste Type
            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "select[name='ddlCollectionPointWastetypes']")))
            wtype_dropdown = driver.find_element(By.CSS_SELECTOR, "select[name='ddlCollectionPointWastetypes']")
            wtype_options = wtype_dropdown.find_elements(By.TAG_NAME, "option")
            selected_wtype = None
            for opt in wtype_options:
                if opt.text.strip().lower() == waste_type_str:
                    selected_wtype = opt
                    break
            if selected_wtype:
                selected_wtype.click()
                print(f"Selected waste type: {selected_wtype.text}")
            else:
                print(f"No exact match for waste type '{waste_type_str}'. Skipping match.")

            wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading")))
            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "select[name='ddlCollectionPoints']")))
            cp_dropdown = driver.find_element(By.CSS_SELECTOR, "select[name='ddlCollectionPoints']")
            cp_options = cp_dropdown.find_elements(By.TAG_NAME, "option")
            for opt in cp_options:
                if opt.text.strip().lower() != "please select":
                    opt.click()
                    print(f"Selected collection point: {opt.text}")
                    break

            next_btn_2 = wait.until(
                EC.element_to_be_clickable(
                    (By.CSS_SELECTOR, "a.btn.btn-success.btn-lg.pull-right.ManifestNext.contract_next[data-bind='click: Next']")
                )
            )
            next_btn_2.click()
            print("Clicked Next after waste type selection.")

            # (F) Weight
            weight_inp = wait.until(EC.presence_of_element_located((By.ID, "txtWeight")))
            weight_inp.clear()
            weight_inp.send_keys(str(weight_value))
            print(f"Entered weight: {weight_value}")
            time.sleep(2)

            wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading")))

            # Physical state -> Solid
            pstate_dropdown = wait.until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "select[name='ddlWasteTypesPhysicalStates']"))
            )
            pstate_options = pstate_dropdown.find_elements(By.TAG_NAME, "option")
            for opt in pstate_options:
                if opt.text.strip().lower() == "solid":
                    opt.click()
                    print("Selected 'Solid'.")
                    break

            time.sleep(1)
            meas_dropdown = driver.find_element(By.CSS_SELECTOR, "select[name='ddlWasteTypesUnitsOfMeasurments']")
            meas_options = meas_dropdown.find_elements(By.TAG_NAME, "option")
            for opt in meas_options:
                if opt.text.strip().lower() == "kg":
                    opt.click()
                    print("Selected 'kg' measurement.")
                    break

            time.sleep(1)
            next_btn_3 = wait.until(
                EC.element_to_be_clickable(
                    (By.CSS_SELECTOR, "a.btn.btn-success.btn-lg.pull-right.ManifestNext.contract_next[data-bind='click: Next']")
                )
            )
            next_btn_3.click()
            print("Clicked Next after weight step.")

            # (G) Facility
            facility_boxes = wait.until(
                EC.presence_of_all_elements_located((By.CSS_SELECTOR, "div.col-md-2.facilty_wt_box"))
            )
            chosen_fac = None
            for fbox in facility_boxes:
                ftext = fbox.find_element(By.TAG_NAME, "p").text.lower()
                if landfill_value in ftext:
                    chosen_fac = fbox
                    break

            if chosen_fac:
                chosen_fac.click()
                print(f"Selected facility matching partial: {landfill_value}")
            else:
                print(f"Facility '{landfill_value}' not found or partial match. Skipping selection.")

            next_btn_4 = wait.until(
                EC.element_to_be_clickable(
                    (By.CSS_SELECTOR, "a.btn.btn-success.btn-lg.pull-right.ManifestNext.contract_next[data-bind='click: Next']")
                )
            )
            next_btn_4.click()
            print("Clicked Next after facility.")

            # (H) Occurrence
            wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".overlay_loading")))
            occ_dropdown = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "select#ddlOccurenceType")))
            occ_options = occ_dropdown.find_elements(By.TAG_NAME, "option")
            for opt in occ_options:
                if opt.text.strip().lower() == occurrence_value:
                    opt.click()
                    print(f"Selected occurrence: {opt.text}")
                    break

            # If "Frequent"
            if occurrence_value == "frequent":
                print("Occurrence => 'Frequent'. Fill schedule fields.")
                schedule_dd = wait.until(
                    EC.presence_of_element_located((By.ID, "ddlscheduletypes"))
                )
                schedule_opts = schedule_dd.find_elements(By.TAG_NAME, "option")
                for so in schedule_opts:
                    if so.text.strip().lower() == "daily":
                        so.click()
                        print("Schedule => Daily")
                        break

                today_str = datetime.datetime.now().strftime("%d/%m/%Y")
                end_date_inp = wait.until(EC.presence_of_element_located((By.ID, "dpScheduleEndDate")))
                end_date_inp.clear()
                end_date_inp.send_keys(today_str)
                print(f"Schedule end date => {today_str}")

                trips_inp = wait.until(EC.presence_of_element_located((By.NAME, "txtTripsPerDay")))
                trips_inp.clear()
                trips_inp.send_keys(str(trips_per_day))
                print(f"Trips Per Day => {trips_per_day}")

                # Submit
                schedule_submit = wait.until(
                    EC.element_to_be_clickable(
                        (By.CSS_SELECTOR, "a.btn.btn-success.bg-dark_green.btn-lg.pull-right.no_border_radius[data-bind='click: ShowConfirmSubmitDialog']")
                    )
                )
                schedule_submit.click()
                print("Clicked Submit after schedule fields.")
            else:
                # Direct Submit
                submit_link = wait.until(
                    EC.element_to_be_clickable(
                        (By.CSS_SELECTOR, "a.btn.btn-success.bg-dark_green.btn-lg.pull-right.no_border_radius[data-bind='click: ShowConfirmSubmitDialog']")
                    )
                )
                submit_link.click()
                print("Clicked final Submit (non-Frequent).")

            # Mark row as "Requested"
            df.at[idx, "DONE"] = "Requested"
            print(f"Row {idx} => Marked DONE as 'Requested'.")

            time.sleep(3)

        except (NoSuchElementException, TimeoutException) as e:
            print(f"Row {idx} => Error: {e}")
            df.at[idx, "DONE"] = "Error"
            continue

    # At the end of all rows for this company, we do NOT quit the browser automatically
    # If you do want to close after finishing each company, uncomment:
    # driver.quit()

print("\nAll companies processed. No explicit driver.quit(). You may close the browser(s) manually if needed.")

# Save final Excel with statuses
df.to_excel(excel_file_path, index=False)
print("Final file saved with updated statuses.")
