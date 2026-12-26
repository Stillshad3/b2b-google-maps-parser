from __future__ import annotations

import asyncio
import logging
import random
import re
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.async_api import Locator, Page, TimeoutError as PlaywrightTimeoutError

logger = logging.getLogger(__name__)

MIN_DELAY = 0.6
MAX_DELAY = 1.8

FEED_SELECTOR = 'div[role="feed"]'
CARD_SELECTOR = f'{FEED_SELECTOR} div[role="article"]'


@dataclass(slots=True)
class Lead:
    name: str = ""
    phone: str = ""
    website: str = ""
    address: str = ""
    rating: str = ""
    reviews_count: str = ""


async def human_delay(a: float = MIN_DELAY, b: float = MAX_DELAY) -> None:
    if a < 0 or b < 0 or a > b:
        raise ValueError("Задержка должна удовлетворять условию 0 <= a <= b")
    await asyncio.sleep(random.uniform(a, b))


async def safe_text(page: Page, selector: str) -> str:
    try:
        element = page.locator(selector).first
        if await element.count() == 0:
            return ""
        value = await element.inner_text(timeout=3_000)
        return value.strip()
    except PlaywrightTimeoutError:
        logger.debug("Тайм-аут при чтении текста по селектору '%s'", selector)
    except Exception:
        logger.debug(
            "Не удалось получить текст по селектору '%s'", selector, exc_info=True
        )
    return ""


async def safe_attr(page: Page, selector: str, attribute: str) -> str:
    try:
        element = page.locator(selector).first
        if await element.count() == 0:
            return ""
        value = await element.get_attribute(attribute, timeout=3_000)
        return value.strip() if value else ""
    except PlaywrightTimeoutError:
        logger.debug(
            "Тайм-аут при чтении атрибута '%s' по селектору '%s'",
            attribute,
            selector,
        )
    except Exception:
        logger.debug(
            "Не удалось получить атрибут '%s' по селектору '%s'",
            attribute,
            selector,
            exc_info=True,
        )
    return ""


async def scroll_results_panel(
    page: Page, max_results: int | None = None
) -> list[Locator]:
    if max_results is not None and max_results < 1:
        raise ValueError("max_results должен быть больше нуля")

    try:
        feed = page.locator(FEED_SELECTOR).first
        await feed.wait_for(state="visible", timeout=15_000)
    except PlaywrightTimeoutError:
        logger.error(
            "Не удалось найти панель результатов. Возможно, изменилась разметка Google Maps."
        )
        return []

    previous_count = -1
    stagnant_rounds = 0
    max_stagnant_rounds = 5

    while stagnant_rounds < max_stagnant_rounds:
        current_count = await page.locator(CARD_SELECTOR).count()

        if max_results is not None and current_count >= max_results:
            current_count = max_results
            break

        if current_count == previous_count:
            stagnant_rounds += 1
        else:
            stagnant_rounds = 0

        previous_count = current_count

        if current_count:
            try:
                await page.locator(CARD_SELECTOR).nth(current_count - 1).scroll_into_view_if_needed(
                    timeout=5_000
                )
            except PlaywrightTimeoutError:
                logger.debug("Последняя карточка не успела появиться в зоне видимости")

        await page.mouse.wheel(0, random.randint(800, 1_400))
        await human_delay(0.8, 1.6)

    total_count = await page.locator(CARD_SELECTOR).count()
    if max_results is not None:
        total_count = min(total_count, max_results)

    cards = [page.locator(CARD_SELECTOR).nth(index) for index in range(total_count)]
    logger.info("Найдено карточек в списке: %s", len(cards))
    return cards


async def open_card_and_extract(page: Page, card: Locator) -> Lead | None:
    lead = Lead()

    try:
        name_element = card.locator(
            'div.qBF1Pd, div[class*="fontHeadlineSmall"]'
        ).first
        if await name_element.count():
            lead.name = (await name_element.inner_text(timeout=5_000)).strip()

        await card.click(timeout=10_000)
        await page.locator("h1").first.wait_for(state="visible", timeout=10_000)
        await human_delay(0.5, 1.0)

        if not lead.name:
            lead.name = await safe_text(page, "h1")

        rating_text = await safe_text(
            page, 'div.F7nice span[aria-hidden="true"]'
        )
        lead.rating = rating_text

        reviews_text = await safe_text(
            page,
            'div.F7nice span[aria-label*="reviews"], '
            'div.F7nice span[aria-label*="отзыв"]',
        )
        if reviews_text:
            lead.reviews_count = re.sub(r"\D", "", reviews_text)
        else:
            rating_block = await safe_text(page, "div.F7nice")
            # В резервном варианте извлекаем последнее числовое значение,
            # не пытаясь преобразовать его в число: счётчик может быть большим.
            match = re.search(r"([\d\s,.]+)\s*\)?\s*$", rating_block)
            if match:
                lead.reviews_count = re.sub(r"\D", "", match.group(1))

        lead.address = await safe_text(
            page, 'button[data-item-id="address"] div.Io6YTe'
        )
        if not lead.address:
            lead.address = await safe_text(
                page, 'button[data-tooltip="Copy address"]'
            )

        lead.phone = await safe_text(
            page, 'button[data-item-id^="phone:tel:"] div.Io6YTe'
        )
        if not lead.phone:
            lead.phone = await safe_text(
                page, 'button[data-tooltip="Copy phone number"]'
            )

        lead.website = await safe_attr(
            page, 'a[data-item-id="authority"]', "href"
        )
        if not lead.website:
            lead.website = await safe_text(
                page, 'a[data-item-id="authority"] div.Io6YTe'
            )

    except PlaywrightTimeoutError:
        logger.warning(
            "Тайм-аут при открытии карточки: %s", lead.name or "неизвестно"
        )
    except Exception:
        logger.exception(
            "Ошибка при обработке карточки '%s'", lead.name or "неизвестно"
        )

    lead.name = " ".join(lead.name.split())
    if not lead.name:
        return None

    return lead


def _safe_excel_text(value: str) -> str:
    """Защищает текстовые значения от интерпретации как формул Excel."""
    text = str(value or "")
    if text.startswith(("=", "+", "-", "@")):
        return "'" + text
    return text


def export_to_excel(leads: list[Lead], filename: str) -> bool:
    if not leads:
        logger.warning("Экспорт отменён: список данных пуст.")
        return False

    if not filename.strip():
        logger.error("Не указан путь для Excel-файла.")
        return False

    output_path = Path(filename).expanduser()

    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)

        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Leads"

        headers = [
            "Название",
            "Телефон",
            "Веб-сайт",
            "Адрес",
            "Рейтинг",
            "Кол-во отзывов",
        ]
        worksheet.append(headers)

        header_fill = PatternFill(
            fill_type="solid",
            start_color="4472C4",
            end_color="4472C4",
        )
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment

        for lead in leads:
            worksheet.append(
                [
                    _safe_excel_text(lead.name),
                    _safe_excel_text(lead.phone),
                    _safe_excel_text(lead.website),
                    _safe_excel_text(lead.address),
                    _safe_excel_text(lead.rating),
                    _safe_excel_text(lead.reviews_count),
                ]
            )

        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(
                    vertical="center",
                    wrap_text=True,
                )
                # Принудительно сохраняем пользовательские данные как текст,
                # чтобы строки не превращались в формулы Excel.
                cell.number_format = "@"
                cell.data_type = "s"

        for column_index, header in enumerate(headers, start=1):
            column_letter = get_column_letter(column_index)
            max_length = len(header)

            for row_index in range(2, worksheet.max_row + 1):
                value = worksheet.cell(row=row_index, column=column_index).value
                if value:
                    max_length = max(max_length, len(str(value)))

            worksheet.column_dimensions[column_letter].width = min(
                max_length + 4, 60
            )

        worksheet.row_dimensions[1].height = 24
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        workbook.save(output_path)
        logger.info("Данные сохранены в файл: %s", output_path.resolve())
        return True

    except (OSError, PermissionError):
        logger.exception("Не удалось сохранить Excel-файл '%s'", output_path)
        return False
    except Exception:
        logger.exception("Непредвиденная ошибка при создании Excel-файла")
        return False
