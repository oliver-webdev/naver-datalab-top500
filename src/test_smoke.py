from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

print(">>> boot")
options = webdriver.ChromeOptions()
# 초기엔 창 보이게. 되면 headless로 전환.
# options.add_argument("--headless=new")
options.add_argument("--window-size=1280,1800")
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
print(">>> driver ok")

driver.get("https://datalab.naver.com/shoppingInsight/sCategory.naver")
print(">>> got url, title:", driver.title)

WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.CSS_SELECTOR, "#content")))
print(">>> content located")

# 페이지 HTML 저장해서 구조 확인
with open("page_source.html", "w", encoding="utf-8") as f:
    f.write(driver.page_source)
print(">>> saved page_source.html")

driver.quit()
print(">>> quit ok")
