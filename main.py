import asyncio
import argparse
import logging
import sys

from playwright.async_api import async_playwright, ViewportSize

from scraper import Lead, human_delay, scroll_results_panel, open_card_and_extract, export_to_excel

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

DEFAULT_SEARCH_QUERY = "Стоматологии Киев"
DEFAULT_OUTPUT_FILE = "leads.xlsx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Сбор публичных карточек из Google Maps")
    parser.add_argument("-q", "--query", default=DEFAULT_SEARCH_QUERY, help="Поисковый запрос")
    parser.add_argument("-o", "--output", default=DEFAULT_OUTPUT_FILE, help="Путь к XLSX-файлу")
    parser.add_argument("-n", "--limit", type=int, default=10, help="Максимум карточек")
    parser.add_argument("--headless", action="store_true", help="Запускать браузер без окна")
    args = parser.parse_args()

    if args.limit < 1:
        parser.error("--limit должен быть больше нуля")
    return args


async def main(args: argparse.Namespace) -> None:
    leads: list[Lead] = []
    seen: set[str] = set()

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=args.headless,
            args=["--disable-blink-features=AutomationControlled"],
        )
        context = await browser.new_context(
            locale="ru-RU",
            viewport=ViewportSize(width=1366, height=900),
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
            ),
        )
        page = await context.new_page()

        try:
            logger.info("Открываю Google Maps и ищу: %s", args.query)
            await page.goto("https://www.google.com/maps", timeout=60000)
            await human_delay(1.5, 2.5)

            for btn_text in ["Согласен", "Принять все", "Accept all", "I agree"]:
                try:
                    btn = page.get_by_role("button", name=btn_text)
                    if await btn.count() > 0:
                        await btn.first.click(timeout=3000)
                        await human_delay(0.5, 1)
                        break
                except Exception as e:
                    logger.debug(f"Кнопка cookie-баннера '{btn_text}' не найдена или не кликнулась: {e}")

            search_box = page.locator('input[name="q"], input#searchboxinput, input[role="combobox"]').first
            await search_box.wait_for(state="visible", timeout=15000)
            await search_box.click()
            await human_delay(0.3, 0.7)
            await search_box.press("Control+A")
            await search_box.fill(args.query)
            await human_delay(0.4, 0.9)
            await page.keyboard.press("Enter")

            try:
                await page.wait_for_selector('div[role="feed"]', timeout=15000)
            except Exception as e:
                logger.error("Google Maps не показал список результатов")
                raise RuntimeError("Список результатов не найден") from e

            cards = await scroll_results_panel(page, max_results=args.limit)

            if not cards:
                logger.warning("Карточки не найдены. Проверьте запрос или разметку страницы.")
                return

            logger.info(f"Начинаю сбор данных по {len(cards)} карточкам...")

            for idx, card in enumerate(cards, start=1):
                logger.info(f"[{idx}/{len(cards)}] Обрабатываю карточку...")
                lead = await open_card_and_extract(page, card)
                if lead:
                    key = f"{lead.name.strip().lower()}|{lead.address.strip().lower()}"
                    if key not in seen:
                        seen.add(key)
                        leads.append(lead)
                        logger.info("  -> %s", lead.name)
                    else:
                        logger.debug("Пропущен дубликат: %s", lead.name)
                await human_delay()

        except Exception as e:
            logger.error("Критическая ошибка выполнения скрипта: %s", e)

        finally:
            await context.close()
            await browser.close()

    if leads:
        export_to_excel(leads, args.output)
    else:
        logger.warning("Нет данных для сохранения — таблица не создана.")


if __name__ == "__main__":
    if sys.platform.startswith("win"):
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    asyncio.run(main(parse_args()))
