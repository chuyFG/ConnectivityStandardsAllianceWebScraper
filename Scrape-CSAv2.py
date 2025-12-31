import xlsxwriter
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time

# --- Setup Driver Options ---
options = webdriver.ChromeOptions()
options.add_argument("--ignore-certificate-errors")
options.add_argument("--allow-running-insecure-content")
# Run in headless mode (no GUI) for faster scraping
# options.add_argument("--headless") 

# --- Initialize Driver ONCE (Outside the loop) ---
driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 10) # Set up an explicit wait

element_list = []
totalpages = 211 

try:
    for page in range(1, totalpages + 1, 1):
        print(f"Scraping page {page} of {totalpages}...")
        
        page_url = f"https://csa-iot.org/csa-iot_products/page/{page}/?p_keywords&p_type%5B0%5D=14&p_program_type%5B0%5D=1049&p_certificate&p_family"
        
        driver.get(page_url)

        try:
            # --- Wait for elements to load ---
            # We wait for the 'entry-title' to appear before trying to read anything
            wait.until(EC.presence_of_element_located((By.CLASS_NAME, "entry-title")))
            
            # --- Find Elements ---
            # NOTE: Use CSS_SELECTOR for complex classes (like ones with spaces/dots)
            titles = driver.find_elements(By.CLASS_NAME, "entry-title")
            
            # "entry-company.notranslate" is a CSS selector syntax, not a single class name.
            # We must use By.CSS_SELECTOR here.
            companies = driver.find_elements(By.CSS_SELECTOR, ".entry-company.notranslate")
            certificates = driver.find_elements(By.CLASS_NAME, "entry-certificate-id")
            excerpts = driver.find_elements(By.CLASS_NAME, "entry-excerpt")

            # --- Extract Data ---
            # Loop through the items found on this specific page
            # We use 'min' to avoid index errors if a field is missing on one row
            min_length = min(len(titles), len(companies), len(certificates))
            
            for i in range(min_length):
                element_list.append([
                    titles[i].text, 
                    companies[i].text, 
                    certificates[i].text, 
                    excerpts[i].text if i < len(excerpts) else "" # Handle missing excerpts safely
                ])
                
        except Exception as e:
            print(f"Error on page {page}: {e}")
            continue

finally:
    # Ensure driver closes even if script crashes
    driver.quit()

# --- Write to Excel ---
print(f"Writing {len(element_list)} rows to Excel...")
with xlsxwriter.Workbook('CSAMasterList.xlsx') as workbook:
    worksheet = workbook.add_worksheet()
    
    # Add Header Row
    headers = ["Title", "Company", "Certificate ID", "Excerpt"]
    worksheet.write_row(0, 0, headers)

    for row_num, data in enumerate(element_list):
        worksheet.write_row(row_num + 1, 0, data)

print("Done.")