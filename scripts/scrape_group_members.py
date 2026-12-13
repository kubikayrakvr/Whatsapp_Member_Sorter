from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import csv
import time

# Setup WebDriver
driver = webdriver.Chrome()
driver.get("https://web.whatsapp.com")
print("Scan the QR code and press Enter")
input()

group_name = "AESK 2026 YENİLER"

# Wait for group to appear and click it
group_element = WebDriverWait(driver, 20).until(
    EC.presence_of_element_located((By.XPATH, f"//span[contains(@title,'{group_name}')]"))
)
group_element.click()

# Open group info panel
info_button = WebDriverWait(driver, 10).until(
    EC.element_to_be_clickable((By.XPATH, "//header//div[@role='button']"))
)
info_button.click()

time.sleep(2)  # wait for participants panel to load

# Scroll participants panel to load all members
participants_panel = driver.find_element(By.XPATH, "//div[@role='dialog']//div[@data-testid='chat-list']")  # adjust if necessary
last_height = driver.execute_script("return arguments[0].scrollHeight", participants_panel)

while True:
    driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight", participants_panel)
    time.sleep(1)
    new_height = driver.execute_script("return arguments[0].scrollHeight", participants_panel)
    if new_height == last_height:
        break  # reached the end
    last_height = new_height

# Extract all participant names
participants = driver.find_elements(By.XPATH, "//div[@role='dialog']//span[@dir='auto']")
member_list = [p.text for p in participants if p.text.strip() != ""]

# Save to CSV
with open("whatsapp_group_members.csv", "w", newline="", encoding="utf-8") as f:
    writer = csv.writer(f)
    writer.writerow(["Name"])
    for member in member_list:
        writer.writerow([member])

print(f"Saved {len(member_list)} members to whatsapp_group_members.csv")
driver.quit()
