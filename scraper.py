import asyncio
import logging
import random
import re
from dataclasses import dataclass
from typing import Optional

from playwright.async_api import Page, TimeoutError as PWTimeoutError
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)

MIN_DELAY = 0.6
MAX_DELAY = 1.8


@dataclass
class Lead:
    name: str = ""
    phone: str = ""
    website: str = ""
    address: str = ""
    rating: str = ""
    reviews_count: str = ""


async def human_delay(a: float = MIN_DELAY, b: float = MAX_DELAY) -> None:
    await asyncio.sleep(random.uniform(a, b))


async def safe_text(page: Page, selector: str) -> str:
    try:
        el = await page.query_selector(selector)
        if el:
            text = (await el.inner_text()).strip()
            return text
    except Exception as e:
        logger.debug(f"safe_text: не удалось получить текст по селектору '{selector}': {e}")
    return ""


async def safe_attr(page: Page, selector: str, attr: str) -> str:
    try:
        el = await page.query_selector(selector)
        if el:
            val = await el.get_attribute(attr)
            return val.strip() if val else ""
    except Exception as e:
        logger.debug(f"safe_attr: не удалось получить атрибут '{attr}' по селектору '{selector}': {e}")
    return ""


async def scroll_results_panel(page: Page, max_results: Optional[int] = None) -> list:
    feed_selector = 'div[role="feed"]'

    try:
        await page.wait_for_selector(feed_selector, timeout=15000)
    except PWTimeoutError:
        logger.error("Не удалось найти панель результатов. Возможно, изменилась разметка Google Maps.")
        return []

    previous_count = 0
    stagnant_rounds = 0
    max_stagnant_rounds = 4

    while True:
        cards = await page.query_selector_all(f'{feed_selector} div[role="article"]')
        current_count = len(cards)

        if max_results and current_count >= max_results:
            cards = cards[:max_results]
            break

        if current_count == previous_count:
            stagnant_rounds += 1
        else:
            stagnant_rounds = 0

        if stagnant_rounds >= max_stagnant_rounds:
            break

        previous_count = current_count

        if cards:
            try:
                await cards[-1].scroll_into_view_if_needed()
            except Exception as e:
                logger.debug(f"Не удалось проскроллить последнюю карточку в зону видимости: {e}")

        await page.mouse.wheel(0, random.randint(800, 1400))
        await human_delay(0.8, 1.6)

    logger.info(f"Найдено карточек в списке: {len(cards)}")
    return cards


async def open_card_and_extract(page: Page, card) -> Optional[Lead]:
    lead = Lead()

    try:
        name_el = await card.query_selector('div.qBF1Pd, div[class*="fontHeadlineSmall"]')
        if name_el:
            lead.name = (await name_el.inner_text()).strip()

        await card.click()
        await human_delay(1.2, 2.2)

        await page.wait_for_selector('h1', timeout=10000)

        if not lead.name:
            lead.name = await safe_text(page, "h1")

        rating_text = await safe_text(
            page, 'div.F7nice span[aria-hidden="true"]'
        )
        lead.rating = rating_text or ""

        reviews_text = await safe_text(page, 'div.F7nice span[aria-label*="reviews"], div.F7nice span[aria-label*="отзыв"]')
        if reviews_text:
            digits = re.sub(r"\D", "", reviews_text)
            lead.reviews_count = digits
        else:
            block = await safe_text(page, "div.F7nice")
            match = re.search(r"([\d\s.,]+)\)?\s*$", block)
            if match:
                lead.reviews_count = re.sub(r"\D", "", match.group(1))

        address = await safe_text(page, 'button[data-item-id="address"] div.Io6YTe')
        if not address:
            address = await safe_text(page, 'button[data-tooltip="Copy address"]')
        lead.address = address

        phone = await safe_text(page, 'button[data-item-id^="phone:tel:"] div.Io6YTe')
        if not phone:
            phone_el = await page.query_selector('button[data-tooltip="Copy phone number"]')
            if phone_el:
                phone = (await phone_el.inner_text()).strip()
        lead.phone = phone

        website = await safe_attr(page, 'a[data-item-id="authority"]', "href")
        if not website:
            website = await safe_text(page, 'a[data-item-id="authority"] div.Io6YTe')
        lead.website = website

    except PWTimeoutError:
        logger.warning(f"Тайм-аут при открытии карточки: {lead.name or 'неизвестно'}")
    except Exception as e:
        logger.warning(f"Ошибка при парсинге карточки '{lead.name or 'неизвестно'}': {e}")

    return lead if lead.name.strip() else None


def export_to_excel(leads: list, filename: str) -> bool:
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Leads"

        headers = ["Название", "Телефон", "Веб-сайт", "Адрес", "Рейтинг", "Кол-во отзывов"]
        ws.append(headers)

        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for col_idx, _ in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment

        ws.row_dimensions[1].height = 22

        for lead in leads:
            ws.append([
                lead.name,
                lead.phone,
                lead.website,
                lead.address,
                lead.rating,
                lead.reviews_count,
            ])

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        for col_idx, header in enumerate(headers, start=1):
            col_letter = get_column_letter(col_idx)
            max_length = len(header)
            for row_idx in range(2, ws.max_row + 1):
                value = ws.cell(row=row_idx, column=col_idx).value
                if value:
                    max_length = max(max_length, len(str(value)))
            ws.column_dimensions[col_letter].width = min(max_length + 4, 60)

        ws.freeze_panes = "A2"

        wb.save(filename)
        logger.info(f"Готово! Данные сохранены в файл: {filename}")
        return True
    except (OSError, PermissionError) as e:
        logger.error(f"Не удалось сохранить Excel-файл '{filename}': {e}")
        return False
