from playwright.sync_api import sync_playwright

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    page = browser.new_page()
    print("Открываю страницу...")
    page.goto("https://www.saucedemo.com/", wait_until="domcontentloaded", timeout=60000)
    print("Успех! Заголовок страницы:", page.title())
    page.wait_for_timeout(5000)  # 5 секунд, чтобы вы успели посмотреть на окно
    browser.close()