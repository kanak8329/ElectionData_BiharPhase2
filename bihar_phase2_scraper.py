import os
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options

# ===========================
# CONFIGURATION
# ===========================
CHROME_DRIVER_PATH = "chromedriver.exe"  # update if needed
OUTPUT_FOLDER = "Bihar_Phase2_ElectionData"
URL = "https://affidavit.eci.gov.in/"

# ===========================
# SETUP BROWSER
# ===========================
options = Options()
options.add_argument("--start-maximized")
driver = webdriver.Chrome(service=Service(CHROME_DRIVER_PATH), options=options)

# ===========================
# MAIN SCRAPER FUNCTION
# ===========================
def scrape_bihar_phase2():
    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)

    driver.get(URL)
    time.sleep(5)

    # Step 1: Apply Filters
    Select(driver.find_element(By.ID, "ddlElectionType")).select_by_visible_text("Assembly GEN-BYE-Election-OCT-NOV-2025")
    time.sleep(1)
    Select(driver.find_element(By.ID, "ddlElectionCategory")).select_by_visible_text("AC - GENERAL")
    time.sleep(1)
    Select(driver.find_element(By.ID, "ddlState")).select_by_visible_text("Bihar")
    time.sleep(2)
    Select(driver.find_element(By.ID, "ddlPhase")).select_by_visible_text("2")
    time.sleep(3)

    # Step 2: Get all constituencies in dropdown
    const_dropdown = Select(driver.find_element(By.ID, "ddlConstituency"))
    constituencies = [opt.text.strip() for opt in const_dropdown.options if opt.text.strip() and "Select" not in opt.text]

    print(f"Found {len(constituencies)} constituencies for Phase 2.")

    for constituency in constituencies:
        print(f"\n📍 Scraping: {constituency}")
        try:
            const_dropdown = Select(driver.find_element(By.ID, "ddlConstituency"))
            const_dropdown.select_by_visible_text(constituency)
            time.sleep(3)

            # Step 3: Extract table rows (if present)
            rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")

            if not rows:
                print(f"⚠️ No data found for {constituency}")
                continue

            data = []
            for row in rows:
                cols = row.find_elements(By.TAG_NAME, "td")
                values = [c.text.strip() for c in cols]
                if values:
                    # Adjust indexes if ECI updates the layout
                    data.append(values)

            # Step 4: Create DataFrame
            df = pd.DataFrame(data, columns=[
                "Candidate Name", "Party Name", "Father’s / Husband’s Name", "Gender",
                "Age", "Address", "Website", "Symbol", "Phone Number", "Email ID",
                "Education", "Cash In Hand", "Balance in Account", "Others"
            ])
            df.insert(0, "Constituency", constituency)

            # Step 5: Save Excel
            output_file = os.path.join(OUTPUT_FOLDER, f"{constituency}_Phase2.xlsx")
            df.to_excel(output_file, index=False)

            print(f"✅ Saved: {output_file}")

        except Exception as e:
            print(f"❌ Error with {constituency}: {e}")

    driver.quit()
    print("\n🎯 All done! Files saved in:", OUTPUT_FOLDER)

# ===========================
# RUN SCRIPT
# ===========================
if __name__ == "__main__":
    scrape_bihar_phase2()
