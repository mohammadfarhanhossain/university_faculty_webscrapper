from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
import pandas as pd
import time
import re

# ==========================================
# QA HELPER FUNCTION
# ==========================================
def get_text_safely(driver, by, selector, timeout=5, use_text_content=False):
    try:
        if use_text_content:
            element = WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((by, selector))
            )
            return element.get_attribute("textContent").strip()
        else:
            element = WebDriverWait(driver, timeout).until(
                EC.visibility_of_element_located((by, selector))
            )
            return element.text.strip()
    except (TimeoutException, NoSuchElementException):
        return "N/A"

# ==========================================
# DATA-DRIVEN MAIN AUTOMATION SCRIPT
# ==========================================
def run_multi_dept_verification(departments_list):
    options = webdriver.ChromeOptions()
    # options.add_argument('--headless') # Uncomment for faster background execution
    driver = webdriver.Chrome(options=options)
    
    all_faculty_results = []
    
    try:
        for dept in departments_list:
            print(f"\n{'='*50}")
            print(f"🚀 Starting verification for Dept: {dept.upper()}")
            print(f"{'='*50}")
            
            main_page_url = f"https://www.kuet.ac.bd/{dept}/faculty"
            
            try:
                driver.get(main_page_url)
                WebDriverWait(driver, 15).until(
                    EC.presence_of_element_located((By.CLASS_NAME, "body-section"))
                )
            except TimeoutException:
                print(f"❌ [FAIL] Could not load main page for {dept.upper()}. Skipping...")
                continue 
                
            print(f"Step 1: Extracting profile links for {dept.upper()}...")
            elements = driver.find_elements(By.CSS_SELECTOR, ".body-section a")
            urls = []
            
            for elem in elements:
                href = elem.get_attribute("href")
                if href and "mailto:" not in href and not href.endswith(('.pdf', '.jpg', '.png', '#', '.doc')):
                    if not href.startswith("http"):
                        if not href.startswith("/"):
                            href = f"/{dept}/" + href
                        href = f"https://www.kuet.ac.bd{href}"
                    
                    if href not in urls and "kuet.ac.bd" in href:
                        urls.append(href)
                        
            print(f"Total {len(urls)} valid links found for {dept.upper()}.\n")

            # Step 2: Loop through profiles
            for url in urls:
                print(f"Testing Profile: {url}")
                try:
                    driver.get(url)
                    
                    try:
                        WebDriverWait(driver, 10).until(
                            EC.presence_of_element_located((By.TAG_NAME, "body"))
                        )
                    except TimeoutException:
                        pass

                    # STRATEGY: Determine Layout
                    is_standard_layout = len(driver.find_elements(By.ID, "profile_des")) > 0
                    is_alternative_layout = len(driver.find_elements(By.CSS_SELECTOR, "#profile .title")) > 0

                    full_text = driver.find_element(By.TAG_NAME, "body").get_attribute("textContent")
                    
                    # BRANCH 1: Standard Layout
                    if is_standard_layout:
                        name = get_text_safely(driver, By.CSS_SELECTOR, "#profile_des h4", timeout=2)
                        designation = get_text_safely(driver, By.CSS_SELECTOR, "#profile_des span", timeout=2)
                        email = get_text_safely(driver, By.CSS_SELECTOR, "#profile_des a[href^='mailto']", timeout=2)
                        
                        try:
                            context_text = driver.find_element(By.ID, "profile_des").text
                        except:
                            context_text = full_text

                    # BRANCH 2: Alternative Layout
                    elif is_alternative_layout:
                        print("  [INFO] Alternative Layout Detected.")
                        try:
                            name = driver.find_element(By.CSS_SELECTOR, "#profile .title h2").get_attribute("textContent").strip()
                        except: name = "N/A"
                        
                        try:
                            designation = driver.find_elements(By.CSS_SELECTOR, "#profile .title h3")[0].get_attribute("textContent").strip()
                        except: designation = "N/A"
                        
                        try:
                            contact_text = driver.find_element(By.ID, "contact").get_attribute("textContent")
                        except NoSuchElementException:
                            contact_text = full_text

                        email_match = re.search(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', contact_text)
                        email = email_match.group(0) if email_match else "N/A"
                        
                        context_text = contact_text

                    # FALLBACK
                    else:
                        print("  [WARNING] Unknown Layout. Brute-force extraction...")
                        name, designation, email = "N/A", "N/A", "N/A"
                        context_text = full_text
                    
                    # Regex for Phone Number
                    phone_match = re.search(r'(\+?880\d{8,10}|01\d{9}|Ext:\s*\d+)', context_text)
                    phone = phone_match.group(0) if phone_match else "N/A"

                    all_faculty_results.append({
                        "Department": dept.upper(),
                        "Name": name.replace("(On Leave)", "").strip() if name != "N/A" else name,
                        "Designation": designation,
                        "Email": email,
                        "Phone": phone,
                        "Profile URL": url
                    })
                    
                except Exception as e:
                    print(f"  [ERROR] Critical failure on {url}: {str(e)[:100]}")
                    
    finally:
        print("\nCleaning up and closing browser...")
        driver.quit()
        
        # Step 3: Save to File
        if all_faculty_results:
            df = pd.DataFrame(all_faculty_results)
            excel_filename = 'kuet_all_teachers_info.xlsx'
            
            df.to_excel(excel_filename, index=False, engine='openpyxl')
            print(f"\n✅ Master File Ready! Saved {len(all_faculty_results)} records to '{excel_filename}'!")
        else:
            print("\n❌ Automation completed, but no data was extracted.")

if __name__ == "__main__":
    # You can add all the departments here now
    target_departments = ["cse", "eee", "me", "ce", "ece", "che", "iem", "bme", "mte", "ese", "mse", "becm", "te", "le", "urp", "arch","math","phy","chem","hum"] 
    run_multi_dept_verification(target_departments)