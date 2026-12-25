# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Обзор

Утилита выгружает организации из Яндекс.Карт в `.xlsx`. Пакет `ymaps_excel_export` (Python 3.10+, Windows, есть Chrome для Selenium). Пользовательская документация по параметрам и режимам — в `README.md`; здесь только то, что нужно знать, чтобы менять код.

## Команды

```powershell
# запуск (точка входа main.py -> cli.main; параметры через переменные окружения)
.\.venv\Scripts\python.exe main.py

# пример запуска ONLINEAPI
$env:MODE="ONLINEAPI"; $env:TEXT="Кафе"; $env:OUT_PREFIX="cafe"; .\.venv\Scripts\python.exe main.py

# тесты (pytest.ini: testpaths=test, pythonpath=.)
.\.venv\Scripts\python.exe -m pytest
.\.venv\Scripts\python.exe -m pytest test/test_pipeline.py -k dedup
.\.venv\Scripts\python.exe -m pytest --continue-on-collection-errors   # чтобы пройти, если часть тестов не импортируется
```

Нет линтера/форматтера/CI. Стабильный набор тестов — не все файлы в `test/`; некоторые закрепляют старые имена функций/полей и падают (см. «Подводные камни»).

## Конфигурация (жёсткое правило)

- Параметры задаются полями `Settings` в `ymaps_excel_export/config.py` и переопределяются **только переменными окружения** (`Settings.from_env()`).
- В `.env` разрешены **только** `YM_API_KEY` / `YMAPIKEY`. `_validate_env_only_api_key()` бросает `RuntimeError` при любом другом ключе — не добавляйте в `.env` ничего кроме ключа.
- `Settings` — frozen dataclass; в тестах меняйте поля через `dataclasses.replace(...)` (пример в `conftest.py`).
- Заголовки и порядок колонок Excel — `Settings.HEADERS`. Источник истины для колонок — `Company.as_excel_row()` + `HEADERS`. Факс 2/3 собираются и хранятся в модели, но в Excel не выводятся.

## Архитектура и поток данных

`cli.main()` → `pipeline.run(st)` → `excel_writer.save_to_excel()`. `run()` собирает `request_meta` (параметры, статистика, ошибки → лист «Запрос») и список `Company` (единая dataclass-модель строки, `models.py`).

1. **Источник (`Settings.MODE`)**:
   - `ONLINEAPI` — `yandex_api.search_bbox()`: пагинация по `search-maps.yandex.ru/v1` (type=biz, rspn при `STRICT_BBOX`, skip до `API_MAX_SKIP`), ретраи на 429/5xx, дедуп по ID. Ошибка не прерывает запуск — сохраняется частичный результат и `request_meta["error"]`.
   - `OFFLINEHTML` — `offline_html.read_offline_input()`: файл или папка с сохранёнными страницами выдачи; парсит боковую панель (`data-object="search-list-item"`); предупреждает, если страница не долистана до конца. Ошибка чтения → пустой Excel с ошибкой.
   - `SELENIUM` (режим по умолчанию) — `selenium_manual_maps.collect_companies_from_selenium_live_maps()`: подключается к debug-Chrome, ждёт Enter пользователя после ручной настройки карты, автопрокручивает панель и **переиспользует парсер `offline_html.build_companies_from_offline_html()`** на `driver.page_source`.
2. **Enrich (`Settings.OFFLINE_ENRICH_MODE`)** — применяется ко всем режимам после сбора:
   - `API` / `APIWEB`: `pipeline._apply_uri_requery_if_needed()` — `yandex_api.fetch_by_uri()` по `Company.uri`, `company_from_feature()`, заполняет **только пустые** поля.
   - `WEB` / `APIWEB`: `web_enrich.enrich_companies_web()` — сначала `requests` на страницу `/maps/org/{ID}`, при captcha/блокировке (`requests_is_blocked`) — `SeleniumPool.get_page_html()`. Рейтинг/кол-во оценок/отзывов берутся каскадом: JSON-LD → встроенный JSON → DOM; перезапись полей управляется `WEB_FORCE_OVERWRITE` (режим работы не перезаписывается никогда). Результаты дописываются в `raw_json["web_enrich"]`.
3. **Excel** — лист «Организации» (строки отсортированы по «Количество оценок» по убыванию, пустые в конце) и лист «Запрос». Файл пишется всегда, даже при ошибке.

- Автоскролл списка в `SELENIUM` (`selenium_manual_maps._scroll_side_panel_to_end`) листает **только колесом мыши** (CDP `Input.dispatchMouseEvent` `mouseWheel`, fallback — Selenium `WheelInput`, затем JS) маленькими шагами `SELENIUM_SCROLL_STEP_PX` (220 px) с паузой `SELENIUM_SCROLL_STEP_SEC` (1 с) и ждёт исчезновения `.search-list-view__spinner`. Не заменяйте это на JS `scrollTop = scrollHeight`/быстрое колесо: такие прыжки на Яндекс.Картах оставляют список в вечном «Загрузка...» (спиннер висит бесконечно, новых запросов к `/maps/api/search` нет), начиная уже с 9 карточек. Перед прокруткой пользователь отвечает на вопрос Y/n после выбора зоны и фильтров.

`SeleniumPool` (`selenium_pool.py`) — общий класс для обоих Selenium-сценариев: запускает `chrome.exe` с `--remote-debugging-port` и `CHROME_PROFILE_DIR`, при необходимости просит пользователя вручную решить captcha в окне (`_safe_input`). `close()` вызывает `driver.quit()`, а не закрывает Chrome; при `SELENIUM_KEEP_CHROME_OPEN` окно остаётся открытым. Не убирайте `driver.quit()`/`pool.close()` — иначе остаётся chromedriver и следующий запуск конфликтует за тот же Chrome.

## Подводные камни

- `Company.ID` — это oid организации (из него строится URL `/maps/org/{ID}` для WEB-enrich, поэтому WEB-enrich пропускает записи с нецифровым ID). `raw_json` заполняется на этапе источника, а `web_enrich` дописывает в него свой блок `web_enrich`.
- WEB-enrich параллелится через `WEB_WORKERS` (ThreadPoolExecutor, per-thread `requests.Session`, Selenium-fallback под lock, глобальный троттлинг `WEB_MIN_INTERVAL_SEC`); по умолчанию 3 (потоки по I/O, per-thread Session, Selenium-fallback под lock, троттлинг 0.15 с).
- «Режим работы» в WEB-enrich берётся из недельного графика карточки (`web_enrich.parse_schedule_from_html`: JSON `workingTime` → `workingTimeText` → meta `openingHours`) в компактном виде (`круглосуточно`, `ежедневно 12:00–00:00`, `пн-ср 12:00–00:00; чт 12:00–21:00; ...`) и перезаписывает статус из выдачи (`Открыто до …`, `До закрытия N мин`). В Excel эта колонка — без переноса, в одну строку.
- При добавлении колонки нужно согласовать: поле `Company`, `as_excel_row()`, `Settings.HEADERS`, заполнение в `yandex_api.company_from_feature()` / `offline_html` / `web_enrich`, список полей в `_apply_uri_requery_if_needed()`. Тест `test_excel_writer.py` проверяет соответствие.
- Тесты в этом репозитории частично устарели относительно текущего кода: `test_web_enrich.py`/`test_web_parse.py` импортируют удалённые функции (`parse_rating_reviews_from_jsonld`, `parse_web_jsonld_rating`) и ломают сбор; падают `test_cli.py`, `test_offline_parse.py`, `test_yandex_api.py` (ожидают старое поведение/ключи). Плюс `test/test_api_parse.py` и др. без префикса `test_*` — не собираются pytest по умолчанию. Не считайте эти падения регрессией от своих правок, но не «чините» тесты ради зелёного прогона без просьбы.
- Артефакты в корне (`project_tree*.txt`, `cc.ps1`, файл с именем-ошибкой git-сообщения, `ChromeProfile9222/`, `results/`, `debug_extra/`) — мусор/данные, не код; не трогать.
