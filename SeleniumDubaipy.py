from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver import ActionChains
import time

# Initialize Chrome WebDriver (ensure the driver is in PATH or provide the executable_path)
driver = webdriver.Chrome()

try:
    # 1. Open the page
    driver.get("https://sso.dm.gov.ae/oxauth/authorize.htm?ui_locales=en&scope=openid+profile+email+dubai_municipality+dm_roles&acr_values=dm_external&response_type=code&redirect_uri=https%3A%2F%2Fhub.dm.gov.ae%2Fopenid%2Fappcallback&state=0807edf7d85e5d&nonce=n-0S6_WzA2Mj&client_id=9d541103-48bd-45ec-b813-99caf59d4717")

    # 2. Enter username
    username_field = WebDriverWait(driver, 20).until(
        EC.presence_of_element_located((By.ID, "loginForm:username"))
    )
    username_field.send_keys("Procentury")

    # 3. Enter password
    password_field = driver.find_element(By.ID, "loginForm:password")
    password_field.send_keys("Fivemwaste5@")

    # 4. Click the login button
    login_button = driver.find_element(By.ID, "Button_cust")
    login_button.click()

    # 5. Click the 'All Services' button
    all_services_button = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//button[@type='button' and contains(@class, 'mx-name-actionButton2')]"))
    )
    all_services_button.click()
    time.sleep(2)

    # 6. Locate the search field and type 'Nafith'
    search_field = WebDriverWait(driver, 20).until(
        EC.visibility_of_element_located((By.XPATH, "//input[@type='search' and @placeholder='Search']"))
    )
    search_field.send_keys("Nafith")
    time.sleep(2)  # Small pause for search results to update

        # 7. Click the relevant service text
    service_text = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//h3[contains(text(), 'Permit For Vehicles to Access Dubai Municipality Waste Disposal Sites (NAFITH)')]"))
    )
    service_text.click()
    time.sleep(2)  # Small pause for the page to respond

    # 8. Click the new 'Apply Now' button
    apply_now_button = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//button[contains(@class, 'mx-name-actionButton7') and contains(@class, 'servApplyBtn') and @data-button-id='261.ServiceCardDetails.ServiceDetailsEnglish.actionButton7']"))
    )
    apply_now_button.click()
    time.sleep(3)


    # Ensure the element is visible by scrolling into view
    activities_button = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'waves-effect waves-dark') and .//span[contains(@class, 'fa arrow')]]"))
    )
    driver.execute_script("arguments[0].scrollIntoView(true);", activities_button)

    # Use ActionChains to click the button
    ActionChains(driver).move_to_element(activities_button).click().perform()
    time.sleep(2)  # Allow time for any resulting actions to complete

    # 10. Click "Vehicle Transactions"
    vehicle_transactions_button = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//a[@href='#!Vehicles_Transactions']"))
    )
    vehicle_transactions_button.click()

    # 11. Click the calendar icon
    calendar_icon = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//i[@class='fa fa-calendar' and @style='cursor:pointer']"))
    )
    calendar_icon.click()

    # 12. Choose today's date
    today_button = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//button[@class='btn-flat picker__today']"))
    )
    today_button.click()

    # 13. Click Filter
    filter_button = driver.find_element(By.ID, "btnFilter")
    filter_button.click()

    # 14. Define a function to export PDFs on the current page
    def export_pdfs_on_page():
        pdf_buttons = WebDriverWait(driver, 20).until(
            EC.presence_of_all_elements_located((By.CSS_SELECTOR, "i.btnexport.btn-icon.btn-pdf"))
        )
        for btn in pdf_buttons:
            btn.click()
            time.sleep(1)

    # 15. Loop through pages until Next button is no longer functional
    while True:
        export_pdfs_on_page()

        # Check if Next button is enabled
        try:
            next_button = driver.find_element(By.ID, "tbl_TotalVehiclesTransaction_next")
            if "disabled" in next_button.get_attribute("class"):
                break  # No more pages available

            next_button.click()
            time.sleep(3)  # Wait for next page to load
        except:
            break

finally:
    # Close browser
    driver.quit()
