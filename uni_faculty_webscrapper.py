from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
import pandas as pd
import time
import re
import logging
import traceback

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
        return None


def get_attribute_safely(driver, by, selector, attribute="href", timeout=5):
    try:
        element = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((by, selector))
        )
        return element.get_attribute(attribute)
    except (TimeoutException, NoSuchElementException):
        return None

# ==========================================
# DATA-DRIVEN MAIN AUTOMATION SCRIPT
# ==========================================
def run_multi_dept_verification(departments_list):
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
    )
    logger = logging.getLogger(__name__)

    options = webdriver.ChromeOptions()
    # options.add_argument('--headless') # Uncomment for faster background execution
    driver = webdriver.Chrome(options=options)

    all_faculty_results = []

    try:
        for dept in departments_list:
            logger.info("%s", "=" * 50)
            logger.info("🚀 Starting verification for Dept: %s", dept.upper())
            logger.info("%s", "=" * 50)
            
            main_page_url = f"https://www.kuet.ac.bd/{dept}/faculty"
            
            try:
                driver.get(main_page_url)
                WebDriverWait(driver, 15).until(
                    EC.presence_of_element_located((By.CLASS_NAME, "body-section"))
                )
            except TimeoutException:
                logger.warning("Could not load main page for %s. Skipping...", dept.upper())
                continue

            logger.info("Step 1: Extracting profile links for %s...", dept.upper())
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
                logger.info("Testing Profile: %s", url)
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
                        # prefer href attribute for mailto links
                        email_href = get_attribute_safely(driver, By.CSS_SELECTOR, "#profile_des a[href^='mailto']", attribute="href", timeout=2)
                        if email_href:
                            email = re.sub(r'^mailto:', '', email_href, flags=re.I)
                        else:
                            email = None

                        try:
                            context_text = driver.find_element(By.ID, "profile_des").text
                        except Exception:
                            context_text = full_text

                    # BRANCH 2: Alternative Layout
                    elif is_alternative_layout:
                        logger.debug("Alternative Layout Detected for %s", url)
                        try:
                            name = driver.find_element(By.CSS_SELECTOR, "#profile .title h2").get_attribute("textContent").strip()
                        except NoSuchElementException:
                            name = None

                        try:
                            designation = driver.find_elements(By.CSS_SELECTOR, "#profile .title h3")[0].get_attribute("textContent").strip()
                        except Exception:
                            designation = None

                        try:
                            contact_text = driver.find_element(By.ID, "contact").get_attribute("textContent")
                        except NoSuchElementException:
                            contact_text = full_text

                        email_match = re.search(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', contact_text)
                        email = email_match.group(0) if email_match else None

                        context_text = contact_text

                    # FALLBACK
                    else:
                        logger.warning("Unknown Layout for %s. Brute-force extraction...", url)
                        name, designation, email = None, None, None
                        context_text = full_text

                    # Regex for Phone Number (normalize candidate and validate digits)
                    phone_match = re.search(r'(\+?\d[\d\-\s()]{6,}\d)', context_text)
                    phone = None
                    if phone_match:
                        candidate = phone_match.group(0)
                        digits = re.sub(r'\D', '', candidate)
                        if 8 <= len(digits) <= 15:
                            phone = candidate.strip()

                    all_faculty_results.append({
                        "Department": dept.upper(),
                        "Name": (name.replace("(On Leave)", "").strip() if name else "N/A"),
                        "Designation": (designation if designation else "N/A"),
                        "Email": (email if email else "N/A"),
                        "Phone": (phone if phone else "N/A"),
                        "Profile URL": url
                    })

                except Exception:
                    logger.exception("Critical failure processing profile %s", url)
                    
    finally:
        logging.getLogger(__name__).info("Cleaning up and closing browser...")
        try:
            driver.quit()
        except Exception:
            logging.getLogger(__name__).exception("Error while quitting the webdriver")
        
        # Step 3: Save to File
        if all_faculty_results:
            df = pd.DataFrame(all_faculty_results)
            excel_filename = 'kuet_all_teachers_info.xlsx'
            try:
                df.to_excel(excel_filename, index=False, engine='openpyxl')
                csv_filename = 'kuet_all_teachers_info.csv'
                try:
                    df.to_csv(csv_filename, index=False, encoding='utf-8-sig')
                    logging.getLogger(__name__).info(
                        "Master files saved: %d records to '%s' and '%s'",
                        len(all_faculty_results), excel_filename, csv_filename,
                    )
                except Exception:
                    logging.getLogger(__name__).exception("Failed to write CSV file %s", csv_filename)
                logging.getLogger(__name__).info("Master File ready: saved %d records to '%s'", len(all_faculty_results), excel_filename)
            except Exception:
                logging.getLogger(__name__).exception("Failed to write Excel file %s", excel_filename)
        else:
            logging.getLogger(__name__).warning("Automation completed, but no data was extracted.")

if __name__ == "__main__":
    # You can add all the departments here now
    target_departments = ["cse", "eee", "me", "ce", "ece", "che", "iem", "bme", "mte", "ese", "mse", "becm", "te", "le", "urp", "arch","math","phy","chem","hum"] 
    run_multi_dept_verification(target_departments)