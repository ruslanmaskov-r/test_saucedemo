"""
Тестовое задание: автоматизация сценария оформления заказа на saucedemo.com
с последующей выгрузкой данных в Excel и сохранением подтверждения заказа в PDF.

Стек: Python 3.11, Playwright (sync API), openpyxl
"""

import os
import re
import sys
from dataclasses import dataclass, asdict
from typing import List, Dict

from playwright.sync_api import sync_playwright, Page, TimeoutError as PlaywrightTimeoutError
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Константы конфигурации
# ---------------------------------------------------------------------------
BASE_URL = "https://www.saucedemo.com/"
USERNAME = "standard_user"
PASSWORD = "secret_sauce"

NUM_PRODUCTS_TO_ADD = 3          # сколько товаров добавляем на шаге 2
INDEX_TO_EXCLUDE = 1             # индекс товара, который "уберём" из данных на шаге 4

OUTPUT_DIR = "output"
PDF_PATH = os.path.join(OUTPUT_DIR, "order_confirmation.pdf")
XLSX_PATH = os.path.join(OUTPUT_DIR, "result.xlsx")

CHECKOUT_FIRST_NAME = "Ruslan"
CHECKOUT_LAST_NAME = "Testov"
CHECKOUT_ZIP = "123456"


# ---------------------------------------------------------------------------
# Структуры данных
# ---------------------------------------------------------------------------
@dataclass
class Product:
    name: str
    description: str
    price: str


@dataclass
class OrderSummary:
    payment_info: str
    shipping_info: str
    tax: str
    total: str


# ---------------------------------------------------------------------------
# Шаги сценария
# ---------------------------------------------------------------------------
def login(page: Page) -> None:
    """Шаг 1: открыть сайт и авторизоваться."""
    page.goto(BASE_URL)
    page.fill("#user-name", USERNAME)
    page.fill("#password", PASSWORD)
    page.click("#login-button")
    # Ждём, пока прогрузится страница каталога товаров
    page.wait_for_selector(".inventory_list")


def add_products_to_cart(page: Page, count: int) -> List[Product]:
    """
    Шаг 2-3: добавить первые `count` товаров в корзину и считать
    их наименование/описание/цену в внутреннюю структуру данных.
    """
    collected: List[Product] = []
    items = page.locator(".inventory_item")
    total_items = items.count()
    count = min(count, total_items)

    for i in range(count):
        item = items.nth(i)

        name = item.locator(".inventory_item_name").inner_text().strip()
        description = item.locator(".inventory_item_desc").inner_text().strip()
        price = item.locator(".inventory_item_price").inner_text().strip()

        # Кнопка "Add to cart" находится внутри карточки конкретного товара
        item.locator("button", has_text="Add to cart").click()

        collected.append(Product(name=name, description=description, price=price))

    return collected


def go_to_cart(page: Page) -> None:
    """Шаг 5: перейти в корзину."""
    page.click(".shopping_cart_link")
    page.wait_for_selector(".cart_list")


def sync_cart_with_local_data(page: Page, on_site_products: List[Product],
                               local_products: List[Product]) -> None:
    """
    Шаг 6: привести содержимое корзины на сайте в соответствие
    с локальной структурой данных.

    Логика: сравниваем множество наименований товаров, которые ДОЛЖНЫ
    остаться (local_products), с тем, что реально добавлено на сайте
    (on_site_products). Для каждого товара, которого нет в local_products,
    но есть на сайте — находим его карточку в корзине по имени и жмём Remove.
    """
    local_names = {p.name for p in local_products}
    site_names = {p.name for p in on_site_products}

    names_to_remove = site_names - local_names

    for name in names_to_remove:
        # Ищем строго ту карточку товара в корзине, которая содержит
        # нужное наименование (has_text гарантирует точный контекст),
        # и кликаем именно по кнопке Remove внутри неё.
        cart_item = page.locator(".cart_item").filter(has_text=name)
        cart_item.locator("button", has_text="Remove").click()

    # Небольшая проверка согласованности после удаления
    remaining_on_site = page.locator(".cart_item").count()
    assert remaining_on_site == len(local_products), (
        f"Рассинхронизация корзины: на сайте {remaining_on_site} товаров, "
        f"ожидалось {len(local_products)}"
    )


def checkout_step_one(page: Page) -> None:
    """Шаг 7-8: нажать Checkout и заполнить форму данных покупателя."""
    page.click("#checkout")
    page.wait_for_selector("#first-name")

    page.fill("#first-name", CHECKOUT_FIRST_NAME)
    page.fill("#last-name", CHECKOUT_LAST_NAME)
    page.fill("#postal-code", CHECKOUT_ZIP)
    page.click("#continue")

    page.wait_for_selector(".summary_info")


def parse_order_summary(page: Page) -> OrderSummary:
    """Шаг 9: спарсить блок Payment/Shipping/Tax/Total на странице Overview."""
    payment_info = page.locator("[data-test='payment-info-value']").inner_text().strip()
    shipping_info = page.locator("[data-test='shipping-info-value']").inner_text().strip()
    tax = page.locator("[data-test='total-info-label']").inner_text().strip()
    total = page.locator("[data-test='total-label']").inner_text().strip()

    return OrderSummary(
        payment_info=payment_info,
        shipping_info=shipping_info,
        tax=tax,
        total=total,
    )


def finish_order(page: Page) -> None:
    """Нажать Finish и дождаться страницы подтверждения заказа."""
    page.click("#finish")
    page.wait_for_selector(".checkout_complete_container")


def save_confirmation_pdf(page: Page, path: str) -> None:
    """
    Шаг 10: скачать чек в PDF при помощи встроенной на странице кнопки
    "Generate PDF order", используя штатный механизм ожидания загрузки
    файлов в Playwright (page.expect_download()).
    """
    os.makedirs(os.path.dirname(path), exist_ok=True)

    # expect_download() должен оборачивать именно то действие, которое
    # инициирует скачивание (клик по кнопке), а не вызываться после него —
    # иначе Playwright может пропустить событие 'download'.
    with page.expect_download() as download_info:
        # Локатор по тексту максимально устойчив к смене верстки/классов:
        # ищем кликабельный элемент (кнопка или ссылка), содержащий нужный текст.
        page.get_by_text("Generate PDF order", exact=False).click()

    download = download_info.value

    # Сохраняем скачанный файл по фиксированному пути PDF_PATH.
    # save_as() сам дожидается полного завершения записи файла на диск.
    download.save_as(path)

    print(f"Файл чека скачан и сохранён: {path} "
          f"(исходное имя файла на сайте: {download.suggested_filename})")

# ---------------------------------------------------------------------------
# Формирование Excel-файла
# ---------------------------------------------------------------------------
def build_excel_report(products: List[Product], order: OrderSummary, path: str) -> None:
    """Шаг 11: сохранить итоговые данные в красиво оформленный result.xlsx."""
    os.makedirs(os.path.dirname(path), exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Order Report"

    # --- Стили ---
    title_font = Font(bold=True, size=14, color="FFFFFF")
    title_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="8EA9DB", end_color="8EA9DB", fill_type="solid")
    label_font = Font(bold=True)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # --- Блок 1: заголовок отчёта ---
    ws.merge_cells("A1:C1")
    ws["A1"] = "SauceDemo — Отчёт по заказу"
    ws["A1"].font = title_font
    ws["A1"].fill = title_fill
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 24

    # --- Блок 2: таблица товаров ---
    ws["A3"] = "Товары в корзине после синхронизации"
    ws["A3"].font = Font(bold=True, size=12)

    headers = ["Наименование", "Описание", "Цена"]
    header_row = 4
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin_border

    row = header_row + 1
    for product in products:
        ws.cell(row=row, column=1, value=product.name).border = thin_border
        ws.cell(row=row, column=2, value=product.description).border = thin_border
        ws.cell(row=row, column=3, value=product.price).border = thin_border

        ws.cell(row=row, column=1).alignment = left_wrap
        ws.cell(row=row, column=2).alignment = left_wrap
        ws.cell(row=row, column=3).alignment = center
        row += 1

    # --- Блок 3: сводка по заказу ---
    order_block_start = row + 2
    ws.cell(row=order_block_start, column=1, value="Информация о заказе").font = Font(bold=True, size=12)

    order_fields = [
        ("Payment Information", order.payment_info),
        ("Shipping Information", order.shipping_info),
        ("Tax", order.tax),
        ("Total", order.total),
    ]

    for i, (label, value) in enumerate(order_fields, start=1):
        r = order_block_start + i
        label_cell = ws.cell(row=r, column=1, value=label)
        value_cell = ws.cell(row=r, column=2, value=value)

        label_cell.font = label_font
        label_cell.border = thin_border
        value_cell.border = thin_border
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        value_cell.alignment = left_wrap

    # --- Автоширина колонок ---
    column_widths = {"A": 28, "B": 55, "C": 18}
    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width

    wb.save(path)


# ---------------------------------------------------------------------------
# Основной сценарий
# ---------------------------------------------------------------------------
def main() -> None:
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    with sync_playwright() as p:
        # headless=True обязателен для корректной генерации PDF в Chromium
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        try:
            # Шаг 1
            login(page)

            # Шаги 2-3
            added_products = add_products_to_cart(page, NUM_PRODUCTS_TO_ADD)
            print("Добавлены на сайте:")
            for p_ in added_products:
                print(f"  - {p_.name} | {p_.price}")

            # Шаг 4: программное исключение товара из данных (без действий на сайте)
            local_products = added_products.copy()
            if 0 <= INDEX_TO_EXCLUDE < len(local_products):
                excluded = local_products.pop(INDEX_TO_EXCLUDE)
                print(f"\nИз локальной структуры данных исключён: {excluded.name}")

            # Шаг 5
            go_to_cart(page)

            # Шаг 6: синхронизация корзины сайта с локальными данными
            sync_cart_with_local_data(page, added_products, local_products)
            print("Корзина на сайте синхронизирована с локальными данными.")

            # Шаги 7-8
            checkout_step_one(page)

            # Шаг 9
            order_summary = parse_order_summary(page)
            print("\nСводка по заказу:")
            print(order_summary)

            finish_order(page)

            # Шаг 10
            save_confirmation_pdf(page, PDF_PATH)
            print(f"\nPDF подтверждения заказа сохранён: {PDF_PATH}")

            # Шаг 11
            build_excel_report(local_products, order_summary, XLSX_PATH)
            print(f"Excel-отчёт сохранён: {XLSX_PATH}")

        except PlaywrightTimeoutError as e:
            print(f"Ошибка ожидания элемента: {e}", file=sys.stderr)
            raise
        finally:
            context.close()
            browser.close()


if __name__ == "__main__":
    main()