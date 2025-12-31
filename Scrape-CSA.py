import xlsxwriter
from selenium import webdriver
from selenium.webdriver.common.by import By

# Create a ChromeOptions object
options = webdriver.ChromeOptions()

# Disable strict SSL requirements
options.add_argument("--ignore-certificate-errors")
options.add_argument("--allow-running-insecure-content")

# Create a new Chrome driver instance with the desired options
#driver = webdriver.Chrome(options=options)

# Open the website
#driver.get("https://csa-iot.org")



# for holding the resultant list
element_list = []
totalpages = 211
for page in range(1, totalpages, 1):
   
    page_url = "https://csa-iot.org/csa-iot_products/page/"+str(page)+"/?p_keywords&p_type%5B0%5D=14&p_program_type%5B0%5D=1049&p_certificate&p_family#post-feed-block-4b75856a1cb81c23f4249ff4dfa85044"
    driver = webdriver.Chrome(options=options)
    driver.get(page_url)
    title = driver.find_elements(By.CLASS_NAME, "entry-title")
    company = driver.find_elements(By.CLASS_NAME, "entry-company.notranslate")
    certificate = driver.find_elements(By.CLASS_NAME, "entry-certificate-id")
    excerpt = driver.find_elements(By.CLASS_NAME, "entry-excerpt")
 
 
    for i in range(len(title)):
        element_list.append([title[i].text, company[i].text, certificate[i].text, excerpt[i].text])
 
print(element_list)
 
with xlsxwriter.Workbook('CSAMasterList.xlsx') as workbook:
    worksheet = workbook.add_worksheet()
 
    for row_num, data in enumerate(element_list):
        worksheet.write_row(row_num, 0, data)


#closing the driver
driver.close()