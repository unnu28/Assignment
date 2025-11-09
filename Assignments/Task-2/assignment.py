from datetime import datetime
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

UDYAM_URL = "https://udyamregistration.gov.in/Udyam_Verify.aspx"
udyam_numbers = [
    "UDYAM-DD-01-0000145",
    "UDYAM-DD-01-1234567",
    "UDYAM-DD-01-0123456",
    "UDYAM-DD-01-0012345",
    "UDYAM-DD-01-0000144"
]
output_file = "Udyam_Verify_Output.xlsx"

driver = webdriver.Chrome()
driver.maximize_window()
records = []

for idx, number in enumerate(udyam_numbers, start=1):
    driver.get(UDYAM_URL)

    try:

        udyam_input = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "ctl00_ContentPlaceHolder1_txtUdyamNo"))
        )
        udyam_input.clear()
        udyam_input.send_keys(number)

        print(f"\n Please complete CAPTCHA and click Verify for: {number}")
        input("   Press Enter here after verification is complete...")

        try:
            WebDriverWait(driver, 3).until(EC.alert_is_present())
            alert = driver.switch_to.alert
            print(f" Invalid Udyam number: {number}")
            alert.accept()
            raise Exception("Invalid Udyam number")
        except TimeoutException:
            pass 
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.XPATH, "//table[contains(., 'Enterprise Type')]"))
        )

        tables = driver.find_elements(By.XPATH, "//table[contains(., 'Enterprise Type')]")
        target_table = tables[-1]  

        rows = target_table.find_elements(By.TAG_NAME, "tr")
        if len(rows) < 2:
            raise Exception("Enterprise data rows not found")

        data_cells = [td.text.strip() for td in rows[1].find_elements(By.TAG_NAME, "td")]
        print(" Raw data row:", data_cells)

        classification_year = data_cells[2] if len(data_cells) > 2 else ""
        enterprise_type = data_cells[3] if len(data_cells) > 3 else ""
        classification_date = data_cells[4] if len(data_cells) > 4 else ""

        status = "Yes" if classification_year and enterprise_type and classification_date else "No"


        records.append({
            "Sr No": idx,
            "Udyam Number": number,
            "Classification Year": classification_year,
            "Enterprise Type": enterprise_type,
            "Classification Date": classification_date,
            "Status": status,
            "Process Date": datetime.now().strftime("%d-%m-%Y")
        })

        print(f" Data captured for {number} | Status: {status}")

    except Exception as e:
        print(f" Failed for {number}: {e}")
        records.append({
            "Sr No": idx,
            "Udyam Number": number,
            "Classification Year": "",
            "Enterprise Type": "",
            "Classification Date": "",
            "Status": "No",
            "Process Date": datetime.now().strftime("%d-%m-%Y")
        })

driver.quit()
df = pd.DataFrame(records)
df.to_excel(output_file, index=False)
print(f"\n All results written to {output_file}")