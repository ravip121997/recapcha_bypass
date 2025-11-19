from selenium_recaptcha_solver import RecaptchaSolver
from selenium.webdriver.common.by import By
from selenium import webdriver
from selenium.webdriver.firefox.service import Service as FirefoxService
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import StaleElementReferenceException, TimeoutException, NoSuchElementException
from webdriver_manager.firefox import GeckoDriverManager
from openpyxl import Workbook
import time
import spacy

# Load SpaCy's pre-trained model
nlp = spacy.load("en_core_web_sm")

import re

def extract_name(description):
    # Process the description with the SpaCy NLP model
    doc = nlp(description)
    # Extract named entities (people's names)
    names = [ent.text for ent in doc.ents if ent.label_ == "PERSON"]
    return names[0] if names else "Not Found"

def extract_email(description):
    # Regex pattern to find an email
    email_pattern = r"([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})"
    match = re.search(email_pattern, description)
    return match.group(0) if match else "Not Found"

def extract_phone(description):
    # Regex pattern to find a phone number (basic example, can be extended)
    phone_pattern = r"(\+?\d{1,2}\s?)?(\(?\d{3}\)?[\s.-]?)?\d{3}[\s.-]?\d{4}"
    match = re.search(phone_pattern, description)
    return match.group(0) if match else "Not Found"


# Set up the Firefox driver
service = FirefoxService(GeckoDriverManager().install())
driver = webdriver.Firefox(service=service)

solver = RecaptchaSolver(driver=driver)

# Create a new Excel workbook and sheet
wb = Workbook()
ws = wb.active
ws.title = "Search Results"
ws.append(["Title", "Link", "Description", "Name","Name Title","Email", "Phone"])  # Adding header row

# Navigate to the Google search URL
query = '"realtor" "houston" "@gmail.com" -intitle:"profiles" -inurl:"dir/" site:www.facebook.com'
url = f"https://www.google.com/search?q={query}"
driver.get(url)

# Wait for the page to load
time.sleep(5)

# Function to scrape results from the current page
def scrape_results():
    try:
        results = driver.find_elements(By.CSS_SELECTOR, "div.g")  # Locate search result containers
        for result in results:
            try:
                title = result.find_element(By.TAG_NAME, "h3").text
                link = result.find_element(By.TAG_NAME, "a").get_attribute("href")
                description = result.find_element(By.XPATH, ".//div[contains(@class,'VwiC3b')]").text
                name = extract_name(description)
                nametitle = extract_name(title)
                email = extract_email(description)
                phone = extract_phone(description)

                # Write the result to the Excel sheet
                ws.append([title, link, description, name, nametitle, email, phone])
                print(f"Title: {title}, Link: {link}, Description: {description}")
            except Exception as e:
                print(f"Error extracting result: {e}")
    except Exception as e:
        print(f"Error fetching results: {e}")

# Function to handle reCAPTCHA
def solve_recaptcha():
    try:
        # Detect if there's a reCAPTCHA on the page
        if "recaptcha" in driver.page_source.lower():
            print("reCAPTCHA detected. Attempting to solve...")
            try:
                recaptcha_iframe = driver.find_element(By.XPATH, '//iframe[@title="reCAPTCHA"]')
            except Exception as e:
                print("An error occurred:", e)
            try:
                solver.click_recaptcha_v2(iframe=recaptcha_iframe)
            except Exception as e:
                print('Error',e)
            try:
                WebDriverWait(driver, 50).until(EC.presence_of_all_elements_located((By.XPATH, '//div[contains(@class,"VwiC3b")]')))
            except Exception as e:
                print("An error occurred:", e)
            print("reCAPTCHA solved successfully.")
        else:
            print("No reCAPTCHA detected.")
    except Exception as e:
        print(f"Error solving reCAPTCHA: {e}")

# Loop through pages
page_number = 1
while True:
    print(f"Scraping page {page_number}...")

    # Scrape results from the current page
    scrape_results()

    # Check for reCAPTCHA and solve if needed
    solve_recaptcha()

    # Look for the "Next" button to go to the next page
    try:
        next_button = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, "//a[@id='pnnext']"))
        )
        next_button.click()  # Click the next page link
        page_number += 1
        time.sleep(5)  # Wait for the next page to load
    except TimeoutException:
        print("No more pages to scrape.")
        break  # Exit the loop if there are no more pages

# Save the workbook to a file
wb.save("google_search_results6.xlsx")

# Close the browser
driver.quit()
