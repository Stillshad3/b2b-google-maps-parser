from __future__ import annotations

import argparse
import asyncio
import logging
import sys
from typing import Sequence

from playwright.async_api import Browser, BrowserContext, ViewportSize, async_playwright

from scraper import (
    Lead,
    export_to_excel,
    human_delay,
    open_card_and_extract,
    scroll_results_panel,
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

DEFAULT_SEARCH_QUERY = "Стоматологии Киев"
DEFAULT_OUTPUT_FILE = "leads.xlsx"


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Сбор публичных карточек из Google Maps"
    )
    parser.add_argument(
        "-q", "--query", default=DEFAULT_SEARCH_QUERY, help="Поисковый запрос"
    )
    parser.add_argument(
        "-o", "--output", default=DEFAULT_OUTPUT_FILE, help="Путь к XLSX-файлу"
    )
    parser.add_argument(
        "-n", "--limit", type=int, default=10, help="Максимум карточек"
    )
    parser.add_argument(
        "--headless", action="store_true", help="Запускать браузер без окна"
    )

    args = parser.parse_args(argv)

    if args.limit < 1:
        parser.error("--limit должен быть больше нуля")
    if not args.query.strip():
        parser.error("--query не может быть пустым")
    if not args.output.strip():
        parser.error("--output не может быть пустым")

    args.query = args.query.strip()
    args.output = args.output.strip()
    return args


def make_deduplication_key(lead: Lead) -> tuple[str, ...]:
    name = lead.name.casefold().strip()
    address = lead.address.casefold().strip()
    phone = lead.phone.casefold().strip()
    website = lead.website.casefold().strip().rstrip("/")

    if address:
        return name, address
    if phone:
        return name, phone
    if website:
        return name, website
    return (name,)


async def main(args: argparse.Namespace) -> int:
    leads: list[Lead] = []
    seen: set[tuple[str, ...]] = set()

    try:
        async with async_playwright() as playwright:
            browser: Browser | None = None
            context: BrowserContext | None = None

            try:
                browser = await playwright.chromium.launch(
                    headless=args.headless,
                    args=["--disable-blink-features=AutomationControlled"],
                )
                context = await browser.new_context(
                    locale="ru-RU",
                    viewport=ViewportSize(width=1366, height=900),
                    user_agent=(
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/125.0.0.0 Safari/537.36"
                    ),
                )
                page = await context.new_page()

                logger.info("Открываю Google Maps и ищу: %s", args.query)
                await page.goto(
                    "https://www.google.com/maps",
                    wait_until="domcontentloaded",
                    timeout=60_000,
                )
                await human_delay(1.5, 2.5)

                for button_text in (
                    "Согласен",
                    "Принять все",
                    "Accept all",
                    "I agree",
                ):
                    try:
                        button = page.get_by_role("button", name=button_text)
                        if await button.count():
                            await button.first.click(timeout=3_000)
                            await human_delay(0.5, 1.0)
                            break
                    except Exception as exc:
                        logger.debug(
                            "Cookie-кнопка '%s' недоступна: %s",
                            button_text,
                            exc,
                        )

                search_box = page.locator(
                    'input[name="q"], input#searchboxinput, input[role="combobox"]'
                ).first
                await search_box.wait_for(state="visible", timeout=15_000)
                await search_box.fill(args.query)
                await search_box.press("Enter")

                cards = await scroll_results_panel(page, max_results=args.limit)
                if not cards:
                    logger.warning(
                        "Карточки не найдены. Проверьте запрос или разметку страницы."
                    )
                else:
                    logger.info(
                        "Начинаю сбор данных по %s карточкам...", len(cards)
                    )

                    for index, card in enumerate(cards, start=1):
                        logger.info(
                            "[%s/%s] Обрабатываю карточку...", index, len(cards)
                        )
                        lead = await open_card_and_extract(page, card)

                        if lead is None:
                            logger.warning(
                                "Карточка %s пропущена: не удалось получить название",
                                index,
                            )
                            continue

                        key = make_deduplication_key(lead)
                        if key in seen:
                            logger.debug("Пропущен дубликат: %s", lead.name)
                            continue

                        seen.add(key)
                        leads.append(lead)
                        logger.info("Получено: %s", lead.name)
                        await human_delay()

            finally:
                # Ресурсы закрываются до выхода из async_playwright.
                if context is not None:
                    try:
                        await context.close()
                    except Exception:
                        logger.exception(
                            "Не удалось корректно закрыть контекст браузера"
                        )
                if browser is not None:
                    try:
                        await browser.close()
                    except Exception:
                        logger.exception("Не удалось корректно закрыть браузер")

    except KeyboardInterrupt:
        logger.warning("Работа прервана пользователем.")
        return 130
    except Exception:
        logger.exception("Критическая ошибка выполнения скрипта")
        return 1

    if not leads:
        logger.warning("Нет данных для сохранения — таблица не создана.")
        return 0

    if not export_to_excel(leads, args.output):
        logger.error("Не удалось сохранить результаты в Excel.")
        return 1

    logger.info("Сбор завершён. Уникальных записей: %s", len(leads))
    return 0


if __name__ == "__main__":
    if sys.platform.startswith("win"):
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    try:
        exit_code = asyncio.run(main(parse_args()))
    except KeyboardInterrupt:
        logger.warning("Работа прервана пользователем.")
        exit_code = 130

    raise SystemExit(exit_code)
