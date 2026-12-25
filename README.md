<h1 align="center">
  <img src="https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white">&nbsp;
  <img src="https://img.shields.io/badge/Excel-.xlsx-217346?logo=microsoftexcel&logoColor=white">&nbsp;
  <img src="https://img.shields.io/badge/Selenium-Chrome%20120%2B-43B02A?logo=googlechrome&logoColor=white">
  <br>
  YMaps Excel Export — ParserYandexMap
</h1>

<p align="center">
  <b>Выгрузка организаций из Яндекс.Карт в Excel (.xlsx) — из API, из сохранённых HTML-страниц или прямо из открытой карты в браузере.</b>
</p>

<p align="center">
  <a href="#-что-умеет-программа">Что умеет</a> •
  <a href="#-установка-и-настройка">Установка</a> •
  <a href="#-режимы-работы-mode">Режимы</a> •
  <a href="#-примеры-использования">Примеры</a> •
  <a href="#-справочник-настроек">Настройки</a> •
  <a href="#-архитектура-и-дерево-модулей">Архитектура</a> •
  <a href="#-формат-excel">Excel</a> •
  <a href="#-частые-проблемы-и-решения">Проблемы</a>
</p>

---

## 📌 Что умеет программа

**YMaps Excel Export** собирает список организаций Яндекс.Карт — кварталов, кафе, стоматологий, автосервисов, спа — и складывает результат в аккуратный `.xlsx`.

В одну таблицу попадает про каждую организацию:

| Поле | Источник |
|---|---|
| Название, адрес, индекс, координаты, категории, рейтинг, количество оценок/отзывов, особенности | список выдачи (любой режим) |
| Телефоны (до 3), email (до 3), сайт, факс, количество отзывов | дозаполнение (enrich) |
| **Режим работы — полный недельный график** | карточка организации (WEB-enrich) |
| Сырой JSON источника (`raw_json`) | для отладки и проверки качества |

**Три источника данных (`MODE`)**

| Режим | Что делает | Плюсы | Минусы |
|---|---|---|---|
| `ONLINEAPI` | Поиск организаций через платный [Yandex Search Maps API](https://yandex.ru/dev/maps/search-maps/) по запросу `TEXT` в области (`CENTER_LON/LAT` + `DIAMETER_KM`) | Быстро, стабильно, официально | Нужен API-ключ |
| `OFFLINEHTML` | Разбор заранее сохранённых HTML-страниц выдачи (\*.html) | Не нужен браузер и ключ, работает офлайн | Список в HTML может быть неполным (надо сохранять после прокрутки до конца) |
| `SELENIUM` *(по умолчанию)* | Открывается Chrome с Яндекс.Картами, вы **руками** выбираете запрос/зону/фильтры/сортировку, после чего программа сама пролистывает список до конца и выгружает всё, что видно в панели | Не нужен ключ; можно использовать фильтры карты (рейтинг, «только с сайтом», сортировки) | Нужен Chrome; возможны капчи (решаются вручную в окне) |

**Дозаполнение (`OFFLINE_ENRICH_MODE`)** — работает после любого источника:

| Режим | Что делает |
|---|---|
| `NONE` | Ничего не дозаполняет |
| `API` | Запрос каждой организации заново через Search Maps API по её `uri` и добавление пустых полей (телефоны, сайт, email, часы и т. п.) |
| `WEB` | Загружает недельную карточку `/maps/org/{id}` через `requests` (+BeautifulSoup), при капче/блокировке подключает Selenium-браузер; добирает контакты, сайт, рейтинг, оценки/отзывы и **недельный график работы** |
| `APIWEB` | Сначала `API`, потом `WEB` для оставшегося |

**Что можно сделать**

- Получить таблицу кафе/салонов/клиник по городу, кварталу или вокруг точки.
- Найти организации «без сайта» (фильтр Яндекса) — база для холодных обзвонов и продаж.
- Отобрать «лучшие» места по району с фильтром `рейтинг > 4.7`, отсортированные по оценкам.
- Получить **график работы** в одну строку для маркетинга/проверки «кто работает в праздники» (данные из карточки содержат актуальные праздничные дни).
- Собрать данные по улице или ТЦ с точными координатами.
- Повторить сбор на следующий месяц и сравнить в Excel.

---

## ⚙️ Установка и настройка

### Требования

- **Python 3.10+**
- **Windows 10/11** (на Linux/macOS тоже работает, кроме пути к `chrome.exe` по умолчанию — задайте `CHROME_EXE`)
- **Google Chrome** (для `SELENIUM` и для Selenium-fallback в `WEB`-enrich) — рекомендуется 120+

### Установка

```powershell
git clone https://github.com/sadovnikovv/ParserYandexMap.git
cd ParserYandexMap

# (рекомендуется) виртуальное окружение
python -m venv .venv
.\.venv\Scripts\Activate.ps1

pip install -r requirements.txt
```

Для разработки/тестов: `pip install -r requirements-dev.txt`.

### Настройка ключа API

Создайте в корне проекта файл `.env` (его не будет в гите — он в `.gitignore`):

```env
YM_API_KEY=ваш_ключ_yandex_search_maps_api
```

> ⚠️ В `.env` разрешено **только** `YM_API_KEY` (или `YMAPIKEY`). Если положить туда `MODE`, `TEXT` и прочее — программа остановится с ошибкой `Запрещено хранить параметры конфигурации в .env` (это правило жёстко зашито в `config.py`).
>
> Все остальные параметры задаются **переменными окружения** (см. [справочник](#-справочник-настроек)) или правкой дефолтов в `ymaps_excel_export/config.py`.

Ключ API обязателен только для `ONLINEAPI` и `OFFLINE_ENRICH_MODE=API/APIWEB`. `SELENIUM` + `WEB` работает вообще без ключа.

---

## 🚀 Быстрый старт

Точка входа — `main.py` (вызывает `ymaps_excel_export.cli.main`). Программа печатает `saved: <путь> rows=<N>` и возвращает код выхода `0` (или `1`, если была ошибка — но файл всё равно сохраняется).

### Пример 1. Live-режим (Selenium): выгрузка списка из живой карты

Самый простой способ — без ключа API.

```powershell
$env:MODE = "SELENIUM"
$env:OFFLINE_ENRICH_MODE = "WEB"     # добавить телефоны, сайт, рейтинг, график
.\.venv\Scripts\python.exe main.py
```

Что происходит по шагам:

1. Откроется Chrome с Яндекс.Картами (профиль `ChromeProfile9222` в корне проекта).
2. Вы **сами** вводите запрос (например «Где поесть»), приближаете карту до нужного района — это и есть зона поиска, — ставите фильтры (рейтинг, «Открыто сейчас», «Есть сайт» и т. п.) и сортировку.
3. В консоли ответьте на вопрос:
   ```
   Автоматически пролистать список до конца? [Y/n]:
   ```
   `Y` (или Enter) — программа сама пролистает панель результата до конца; затем после нажатия Enter она **сразу** собирает то, что есть в списке (без повторной прокрутки).
4. Затем `Enter` — экспорт **того списка, который вы видите**. Программа сама подгрузит телефоны/сайты/рейтинг/график по каждой организации.
5. Результат: `results\out_ГГГГ-ММ-ДД_ЧЧ-ММ-СС.xlsx`.

> Если список длинный (сотни карточек) — увеличить лимит времени прокрутки: `$env:SELENIUM_SCROLL_MAX_SEC = "900"`.

> В логе при WEB-дозаполнении после каждой организации печатается прогресс: `[ENRICH] 45/172 (26%) ok=44 fail=1 | 0.52 шт/с | прошло 1:26 | осталось ≈ 3:04  oid=... ok` — сколько уже обработано, процент, скорость и оценка времени до конца.

### Пример 2. ONLINEAPI: поиск по городу/кафе вокруг точки

```powershell
$env:MODE = "ONLINEAPI"
$env:TEXT = "кафе"
$env:CENTER_LON = "37.6173"; $env:CENTER_LAT = "55.7558"   # Москва
$env:DIAMETER_KM = "3"                                    # область 3 км
$env:RESULTS_PER_PAGE = "50"
$env:MAX_SKIP = "1000"                                   # собрать до 1000
$env:OFFLINE_ENRICH_MODE = "API"
$env:SLEEP_SEC = "0.7"                                   # пауза между запросами API
.\.venv\Scripts\python.exe main.py
```

Нужен `YM_API_KEY` в `.env`. Результат — файл в `results\` со строками, отсортированными по количеству оценок (по убыванию).

### Пример 4. Быстрое дозаполнение (3–4 потока)

```powershell
$env:OFFLINE_ENRICH_MODE = "WEB"
$env:WEB_WORKERS = "3"            # 3 — дефолт; 3–4 безопасно; 1 = последовательно
$env:WEB_MIN_INTERVAL_SEC = "0.15" # не шуровать запросами чаще, чем раз в 0.15 с на все потоки
$env:WEB_REQUEST_PAUSE_SEC = "0.5" # пауза после каждого запроса в потоке
.\.venv\Scripts\python.exe main.py
```

Оценка: один запрос карточки занимает ~0.4–0.7 с, при последовательном режиме 172 карточки ≈ 3–4 мин; с 3 потоками и паузой 0.5 с — около 1.5 мин. Если появится массовая капча, снизьте `WEB_WORKERS` до 2 и увеличьте `WEB_MIN_INTERVAL_SEC`.

### Пример 3. OFFLINEHTML: разбор сохранённых страниц

1. Откройте нужную выдачу Яндекс.Карт в браузере, **пролистайте боковую панель до конца**, сохраните страницу целиком (Ctrl+S) в `html\`.
2. Запустите:

```powershell
$env:MODE = "OFFLINEHTML"
$env:OFFLINE_HTML_INPUT = ".\html"          # файл или папка с *.html
$env:OFFLINE_ENRICH_MODE = "APIWEB"
.\.venv\Scripts\python.exe main.py
```

> Если страница сохранена без прокрутки до конца, в логе будет предупреждение `Похоже, выдача НЕ пролистана до конца (нет блока add-business-view)`.

---

## 🧭 Режимы работы (`MODE`)

### Сводка режимов

| Что | Значение |
|---|---|
| `MODE` | `SELENIUM` (дефолт) / `OFFLINEHTML` / `ONLINEAPI` |
| `OFFLINE_ENRICH_MODE` | `NONE` / `API` / `WEB` / `APIWEB` |
| Файл выхода | `OUT_DIR\OUT_PREFIX_UTC-время.xlsx` (по умолчанию `results\out_...xlsx`) |

### SELENIUM live — как это работает

- **Запуск Chrome.** При старте проверяется `DEBUG_PORT` (по умолчанию `9222`, `is_debug_chrome_alive`). Если Chrome с remote debugging уже запущен — программа к нему подключается, иначе запускает `CHROME_EXE` с `--remote-debugging-port`, профилем `CHROME_PROFILE_DIR` и `about:blank`. Далее Selenium цепляется через `debuggerAddress` (`SeleniumPool.ensure`).
- **Капча.** Если обнаружена капча/блокировка (`selenium_is_blocked`: URL `showcaptcha`, форма/iframe капчи, текст «Подтвердите, что запросы отправляли вы») — программа попросит решить её вручную в окне Chrome и нажать Enter.
- **Автопрокрутка (колесом!).** `_scroll_side_panel_to_end` листает боковую панель **маленькими шагами колеса мыши** (`SELENIUM_SCROLL_STEP_PX`=220 px, пауза `SELENIUM_SCROLL_STEP_SEC`≈1 с). После каждого шага программа ждёт, пока исчезнет «Загрузка...» (`.search-list-view__spinner`), и только потом крутит дальше. Выход — по маркеру конца списка (`add-business-view`), по тишине `SELENIUM_SCROLL_QUIET_BREAK_SEC` (по умолчанию 180 с без прироста карточек) или по `SELENIUM_SCROLL_MAX_SEC`.
  - Почему именно колесо: при JS-прыжках `scrollTop = scrollHeight` (и больших шагах колеса) список на Яндекс.Картах периодически «залипает» на «Загрузка...» навсегда: новых запросов к `/maps/api/search` нет, и спиннер висит бесконечно (наблюдалось на 9, 47, 71, 96, 124, 174, 188… карточках). Медленное колесо с ожиданием спиннера в тестах давало 76→149 карточек без единого зависания.
  - Если спиннер висит дольше `SELENIUM_SCROLL_SPINNER_HANG_SEC` (25 с) — программа сама сдвигает колесо на шаг вверх и вниз (до 5 попыток), а после — останавливается и сохраняет всё, что уже собрано.
- **Разбор выдачи.** Текст панели парсится тем же `offline_html.build_companies_from_offline_html()` (селектор `[data-object="search-list-item"][data-id]`), после чего применяется enrich.
- **Карточки в новых вкладках** (для enrich): `SELENIUM_OPEN_URL_IN_NEW_TAB` (новая вкладка для `/maps/org/{id}`), `SELENIUM_RETURN_TO_ORIGINAL_TAB` (вернуться на вкладку выдачи).
- **Chrome не закрывается** после работы при `SELENIUM_KEEP_CHROME_OPEN=True` (дефолт) — удобно для серии запусков.

### OFFLINEHTML — парсинг сохранённых страниц

`offline_html.read_offline_input(path)` берёт файл или папку `*.html`, извлекает из боковой панели: `data-id` (oid), `data-coordinates` («lon,lat»), название, адрес, категорию, рейтинг, количество оценок/отзывов, статус работы и ссылку `/maps/org/...`. Дубликаты по `ID` схлопываются.

### ONLINEAPI — Yandex Search Maps API

`yandex_api.search_bbox(st, bbox)`:

- Endpoint `https://search-maps.yandex.ru/v1`, параметры: `apikey`, `text`, `lang`, `type=biz`, `bbox`, `rspn=(1 если STRICT_BBOX else 0)`, `results`, `skip`.
- `bbox` строится из `CENTER_LON`, `CENTER_LAT`, `DIAMETER_KM`: `lon1,lat1~lon2,lat2`.
- Пагинация `skip` до `API_MAX_SKIP` (1000) и до `MAX_SKIP` записей (0 = без лимита).
- Повторы с экспоненциальным бэкоффом для 429/5xx; при 403 — ошибка ключа.
- Дедупликация по `ID` организации.
- `company_from_feature()` раскладывает фичу по колонкам `Company` (телефоны/email/факсы обрезаются до `MAX_PHONES`/`MAX_EMAILS`/`MAX_FAXES`, категории — до `MAX_CATEGORIES_MAIN`, прочие — в `Категории (прочие)`, адрес и индекс — из `Address`, часы — из `Hours.text`, особенности — из `Features`).
- `fetch_by_uri()` — то же самое, но по `uri` (для дозаполнения `API`-enrich).

---

## 🧩 Возможности и что за что отвечает

### 🔌 Дозаполнение (enrich)

**API (uri-requery).** `pipeline._apply_uri_requery_if_needed`: если `ENABLE_URI_REQUERY=1` и есть `YMAPIKEY`, для каждой организации с `uri` вызывается `yandex_api.fetch_by_uri()`; ответ разбирается `company_from_feature()`; из него **заполняются только пустые поля** (`fill_if_empty`): индекс, сайт, телефоны, email, режим, рейтинг, кол-во оценок/отзывов, категории, особенности, факсы, прочие категории.

**WEB.** `web_enrich.enrich_companies_web` для каждой организации с цифровым `ID`:

1. Загружает `https://yandex.ru/maps/org/{ID}` через `requests` (3 попытки при сетевых сбоях/5xx, таймаут `WEB_TIMEOUT_SEC`), `Accept-Language: ru-RU`.
2. Если `requests_is_blocked()` (капча по URL/форме/iframe/тексту) — берёт HTML через Selenium (`SeleniumPool.get_page_html`, ждёт контакты `SELENIUM_WAIT_CONTACTS_SEC`).
3. Разбирает:
   - **контакты** — `tel:`/`mailto:`/`itemprop="url"`/meta description → телефоны (нормализация к `+7…` и дедуп), email, сайт;
   - **рейтинг, количество оценок, отзывов** — каскад: JSON-LD (`aggregateRating`) → встроенный JSON (`ratingValue`, `reviewCount`, `ratingCount`/`ratingsCount`) → DOM-эвристики (`business-rating-amount-view`: «N оценок» / «M отзывов», «(N)»);
   - **график работы** — `parse_schedule_from_html()`: сначала JSON `workingTime` (7 дней пн..вс, интервалы `from→to`), затем готовый текст `workingTimeText`, иначе meta `itemprop="openingHours"`. Если график найден — **перезаписывает** поле «Режим работы» (статус вида «Открыто до 21:00» / «До закрытия 9 мин» заменяется на компактный недельный график). Если графика нет — старое поведение: дозаполняет пустое поле статусом.
4. Перезапись остальных полей управляется `WEB_FORCE_OVERWRITE` (по умолчанию `1` — перезаписывать). В `raw_json["web_enrich"]` пишется трассинг: используемый транспорт, итоговый URL, найденные значения, сколько полей изменено.

Примеры формата графика в колонке «Режим работы»:

| Карточка | Значение в Excel |
|---|---|
| Все дни 24/7 | `круглосуточно` |
| Все дни одинаково | `ежедневно 12:00–00:00` |
| Разные дни | `пн-чт 12:00–00:00; пт 12:00–21:00; сб-вс 12:00–00:00` |
| Часть дней 24/7 | `пн-чт круглосуточно; пт 08:00–19:00; сб-вс круглосуточно` |
| Выходные | `вт-пт 11:00–16:30; сб 11:00–16:00` |
| Несколько интервалов | `ежедневно 10:00–14:00, 17:00–22:00` |

> Другие открытые парсеры график не собирают (например, [aramegab/yandex-maps-parser](https://github.com/aramegab/yandex-maps-parser) — только meta `openingHours`; остальные берут статус или ничего).

### 🧱 Утилиты `utils.py`

`bbox_from_center_diameter_km` (bbox из центра и диаметра), `dedup_keep_order`, `pick_n`, `safe_join`, `oid_from_uri`, `apply_field`, `json_dumps_safe`, `safe_str`, `now_str_for_filename`, `now_iso_local`, `log`, `env_str/int/float/bool01` (чтение переменных окружения с `1/0/true/false/yes/no/on/off`).

### 📊 Excel-вывод

См. [Формат Excel](#-формат-excel).

---

## 📖 Справочник настроек

Все параметры — переменные окружения (или поля frozen-dataclass `Settings` в `config.py`). Значения по умолчанию — там же.

### Режим и вход

| Переменная | По умолчанию | Описание |
|---|---|---|
| `MODE` | `SELENIUM` | `ONLINEAPI` / `OFFLINEHTML` / `SELENIUM` |
| `OFFLINE_HTML_INPUT` | `./html` | Папка или файл `*.html` для `OFFLINEHTML` |
| `OFFLINE_ENRICH_MODE` | `WEB` | `NONE` / `API` / `WEB` / `APIWEB` |

### API и ONLINEAPI

| Переменная | По умолчанию | Описание |
|---|---|---|
| `YM_API_KEY` | — | Ключ API. **Единственное, что можно хранить в `.env`.** Альтернатива `YMAPIKEY` |
| `TEXT` | `Где поесть` | Поисковый запрос |
| `LANG` | `ru_RU` | Язык ответа API |
| `CENTER_LON` | `37.6173` | Долгота центра поиска |
| `CENTER_LAT` | `55.7558` | Широта центра поиска |
| `DIAMETER_KM` | `1.0` | Диаметр области поиска, км |
| `RESULTS_PER_PAGE` | `50` | Размер страницы API |
| `MAX_SKIP` | `10` | Максимум записей всего (0 = без лимита; внутренний предел API 1000) |
| `STRICT_BBOX` | `1` | `1` — строго в bbox (`rspn=1`) |
| `SLEEP_SEC` | `0.5` | Пауза между запросами (при 429 увеличьте) |

### Ограничители колонок

| Переменная | По умолчанию | Описание |
|---|---|---|
| `MAX_PHONES` | `3` | Максимум телефонов |
| `MAX_EMAILS` | `3` | Максимум email |
| `MAX_FAXES` | `3` | Максимум факсов (в Excel выводится только «Факс 1») |
| `MAX_CATEGORIES_MAIN` | `3` | Максимум основных категорий (остальные → «Категории (прочие)») |

### Выход

| Переменная | По умолчанию | Описание |
|---|---|---|
| `OUT_DIR` | `./results` | Папка результатов |
| `OUT_PREFIX` | `out` | Префикс имени файла |

### WEB-enrich

| Переменная | По умолчанию | Описание |
|---|---|---|
| `WEB_FORCE_OVERWRITE` | `1` | Перезаписывать заполненные поля |
| `WEB_MAX_ITEMS` | `0` | Лимит организаций на enrich (0 = без лимита) |
| `WEB_TIMEOUT_SEC` | `12` | Таймаут сетевых запросов, сек |
| `WEB_WORKERS` | `3` | Сколько карточек дозаполнять параллельно (потоки по I/O). 3–4 — разумно; 1 — последовательно; при 8+ Яндекс может чаще показывать капчу |
| `WEB_MIN_INTERVAL_SEC` | `0.15` | Минимальный интервал между стартами запросов на все потоки, сек (ограничитель нагрузки; `0` — без ограничения) |
| `WEB_REQUEST_PAUSE_SEC` | `0.5` | Пауза после каждого запроса карточки в потоке, сек (раньше здесь была общая `SLEEP_SEC`) |
| `ENABLE_URI_REQUERY` | `1` | Включает `API`-requery при `OFFLINE_ENRICH_MODE=API/APIWEB` |
| `ENABLE_WEB_FALLBACK_FOR_RATING` | `1` | Флаг (хранится в метаданных; WEB-enrich делает Selenium-fallback при капче) |

### Chrome / Selenium (remote debugging) — общее

| Переменная | По умолчанию | Описание |
|---|---|---|
| `CHROME_EXE` | `C:\Program Files\Google\Chrome\Application\chrome.exe` | Путь к Chrome |
| `DEBUG_HOST` | `127.0.0.1` | Хост remote debugging |
| `DEBUG_PORT` | `9222` | Порт remote debugging (если Chrome уже запущен на этом порту — подключение к нему) |
| `CHROME_PROFILE_DIR` | `<корень>\ChromeProfile9222` | Профиль Chrome (куки, сессия) |
| `CHROME_START_TIMEOUT_SEC` | `15` | Ожидание запуска debug-Chrome |
| `SELENIUM_HEADLESS` | `0` | Запуск без окна (`1`) или с окном (`0`) |
| `SELENIUM_PAGE_WAIT_SEC` | `1.0` | Пауза после открытия страницы |
| `SELENIUM_WAIT_CONTACTS_SEC` | `12` | Ожидание появления контактов/сайта в карточке |
| `CLOSE_EXISTING_DEBUG_CHROME` | `0` | Флаг закрытия существующего debug-Chrome (безопасно закрыть чужой процесс нельзя — пишется предупреждение) |

### SELENIUM live-режим

| Переменная | По умолчанию | Описание |
|---|---|---|
| `SELENIUM_START_URL` | `https://yandex.ru/maps/` | Стартовый URL |
| `SELENIUM_WAIT_FOR_ENTER` | `1` | Ждать Enter пользователя (и спрашивать про автоскролл) |
| `SELENIUM_SCROLL_TO_END` | `1` | Автоматически пролистывать панель до конца |
| `SELENIUM_SCROLL_MAX_SEC` | `180` | Максимальное время прокрутки, с. **Для больших выдач ставьте 600–900** |
| `SELENIUM_SCROLL_STEP_SEC` | `1.0` | Пауза между шагами колеса, с (не уменьшайте без нужды — см. предупреждение про «Загрузка...») |
| `SELENIUM_SCROLL_STEP_PX` | `220` | Размер шага колеса, px |
| `SELENIUM_SCROLL_STABLE_ROUNDS` | `8` | Справочный параметр стабильности |
| `SELENIUM_SCROLL_QUIET_BREAK_SEC` | `180` | Сколько секунд без прироста карточек считать концом списка |
| `SELENIUM_SCROLL_SPINNER_HANG_SEC` | `25` | Сколько ждать зависший спиннер перед попыткой «разбудить» (вверх-вниз) |
| `SELENIUM_LIST_ITEM_CSS` | `[data-object="search-list-item"][data-id]` | Селектор карточек в выдаче |
| `SELENIUM_END_MARKER_CSS` | `[class*="add-business-view"]` | Селектор маркера «конец списка» |
| `SELENIUM_OPEN_URL_IN_NEW_TAB` | `1` | Открывать карточки в новой вкладке |
| `SELENIUM_RETURN_TO_ORIGINAL_TAB` | `1` | Возвращаться на вкладку выдачи |
| `SELENIUM_KEEP_CHROME_OPEN` | `1` | Не закрывать Chrome после работы |

### Логи

| Переменная | По умолчанию | Описание |
|---|---|---|
| `VERBOSE` | `1` | Подробный вывод в консоль |

---

## 🗂️ Архитектура и дерево модулей

```
ParserYandexMap/
├── main.py                          # точка входа: from ymaps_excel_export.cli import main
├── requirements.txt                 # requests, beautifulsoup4, openpyxl, selenium, python-dotenv
├── requirements-dev.txt             # pytest, requests-mock
├── pytest.ini                       # testpaths=test, pythonpath=.
├── .env.example                     # шаблон: YM_API_KEY=PUT_YOUR_KEY_HERE
├── CLAUDE.md                        # заметки для ИИ-ассистента (команды, подводные камни)
│
├── ymaps_excel_export/              # весь код пакета
│   ├── cli.py                       # main(): Settings.from_env() -> pipeline.run() -> log/exit code
│   ├── config.py                    # Settings (frozen dataclass), from_env(), валидация .env
│   ├── pipeline.py                  # run(): выбор источника -> enrich -> save_to_excel
│   ├── models.py                    # Company (строка Excel), RunResult
│   ├── yandex_api.py                # ONLINEAPI: search_bbox, fetch_by_uri, company_from_feature
│   ├── offline_html.py              # OFFLINEHTML: read_offline_input, parse_side_panel_items
│   ├── selenium_pool.py             # SeleniumPool: запуск/подключение debug-Chrome, get_page_html
│   ├── selenium_manual_maps.py      # SELENIUM live: выбор вкладки, Y/n, автоскролл колесом, сбор
│   ├── web_enrich.py                # WEB-enrich: карточка org, рейтинг/контакты/график, каскады
│   ├── excel_writer.py              # листы «Организации» и «Запрос», форматы, ширины, высоты
│   └── utils.py                     # env_*, bbox, dedup, pick_n, safe_str, json_dumps_safe...
│
├── test/                            # автотесты (pytest)
│   ├── conftest.py                  # фикстура st_base (tmp OUT_DIR, быстрые таймауты)
│   ├── test_cli.py / test_utils.py / test_pipeline.py
│   ├── test_excel_writer.py / test_yandex_api.py / test_web_enrich.py
│   └── test_api_parse.py / test_offline_parse.py / test_web_parse.py
│
├── html/                            # (локально, не в гите) входные HTML для OFFLINEHTML
├── results/                         # (локально, не в гите) выходные .xlsx
├── ChromeProfile9222/               # (локально, не в гите) профиль debug-Chrome
└── debug_extra/                     # (локально, не в гите) отладочные дампы
```

### Кто за что отвечает

```
cli.main()
└── pipeline.run(st)                         # сборка request_meta, оркестрация
    │
    ├── [MODE=ONLINEAPI]  yandex_api.search_bbox(st, bbox)      # пагинация API, дедуп
    ├── [MODE=OFFLINEHTML] offline_html.read_offline_input()    # парсинг *.html выдачи
    ├── [MODE=SELENIUM]   selenium_manual_maps.collect_companies_from_selenium_live_maps(st)
    │     ├── selenium_pool.SeleniumPool.ensure()               # attach/старт debug-Chrome
    │     ├── _ensure_maps_tab / _safe_input                    # вкладка Я.Карт, Y/n, Enter
    │     ├── _scroll_side_panel_to_end()                       # колесо + ожидание спиннера
    │     ├── offline_html.build_companies_from_offline_html()  # разбор page_source
    │     └── selenium_is_blocked()                             # капча/challenge
    │
    ├── [enrich API|APIWEB]  pipeline._apply_uri_requery_if_needed()
    │     └── yandex_api.fetch_by_uri + company_from_feature    # только пустые поля
    │
    ├── [enrich WEB|APIWEB]  web_enrich.enrich_companies_web()
    │     ├── http_get_org_page (requests) -> requests_is_blocked -> SeleniumPool.get_page_html
    │     ├── parse_web_contacts_fast, parse_rating_counts_of_jsonld/embedded/DOM
    │     └── parse_schedule_from_html (workingTime JSON -> workingTimeText -> openingHours)
    │
    └── excel_writer.save_to_excel()       # «Организации» (сорт. по оценкам) + «Запрос»
```

### Подробно по модулям

| Модуль | Ответственность |
|---|---|
| `config.py` | `Settings` — frozen dataclass со всеми параметрами и дефолтами; `from_env()` читает окружение; `_validate_env_only_api_key()` запрещает в `.env` всё, кроме `YM_API_KEY`/`YMAPIKEY`; `HEADERS` — порядок колонок |
| `models.py` | `Company` — единая dataclass-строка; `as_excel_row()` переводит её в словарь заголовков Excel; `RunResult` |
| `pipeline.py` | `run(st)` — вызывает источник по `MODE`, затем цепочку enrich, всегда сохраняет Excel (даже при ошибке); `_build_request_meta` — параметры + статистика + ошибки → лист «Запрос» |
| `yandex_api.py` | `search_bbox` (ONLINEAPI), `fetch_by_uri` (API-enrich), `company_from_feature` (разбор фичи API), парсеры контактов/категорий/адреса/часов/особенностей, ретраи 429/5xx с бэкоффом |
| `offline_html.py` | `read_offline_input` / `parse_side_panel_items` — разбор боковой панели выдачи из HTML: oid, координаты, название, адрес, категория, рейтинг, оценки/отзывы, статус, ссылка; эвристика `offline_html_is_scrolled_to_end` по `add-business-view` |
| `selenium_pool.py` | `is_debug_chrome_alive`, `start_debug_chrome`, `wait_debug_chrome`; `SeleniumPool.ensure` — запуск или подключение к Chrome; `get_page_html` — открыть URL (новая вкладка + возврат), разрешить капчу вручную, подождать контакты; `selenium_is_blocked`; `close()` — `driver.quit()` (Chrome при `keep_chrome_open` остаётся) |
| `selenium_manual_maps.py` | `collect_companies_from_selenium_live_maps` — сценарий `SELENIUM`: вкладка карты, проверка капчи, вопрос Y/n про автоскролл, ожидание Enter, прокрутка колесом (`_wheel_scroll`, `_scroll_state`, `_scroll_side_panel_to_end`), разбор `page_source` через `offline_html` |
| `web_enrich.py` | `enrich_companies_web` / `enrich_company_from_web`; `http_get_org_page`, `requests_is_blocked`, `parse_web_contacts_fast`; `parse_rating_counts_from_jsonld` / `_from_embedded_json` / `parse_counts_from_dom`; `parse_schedule_from_html`, `format_weekly_schedule`, `parse_worktime_from_html`; `set_if_needed` (заполнение с учётом перезаписи); запись трассировки в `raw_json["web_enrich"]` |
| `excel_writer.py` | `write_companies_sheet` — лист «Организации» (сортировка по «Количество оценок» по убыванию, пустые в конце; числовые форматы; «Режим работы» и `raw_json` — без переноса в одну строку; автоширина до 60; высота строк 15/30 pt; автофильтр и закреплённая шапка); `write_request_sheet` — лист «Запрос»; `save_to_excel` |
| `utils.py` | Вспомогательные функции: `env_str/int/float/bool01`, `bbox_from_center_diameter_km`, `dedup_keep_order`, `pick_n`, `safe_join`, `oid_from_uri`, `apply_field`, `json_dumps_safe`, `safe_str`, `now_str_for_filename`, `now_iso_local`, `log` |
| `cli.py` | `main()` — читает настройки, запускает пайплайн, печатает `saved: путь rows=N`, `sys.exit(0/1)` |
| `utils` / `models` | — |
| `html/`, `results/`, `debug_extra/`, `ChromeProfile9222/` | Данные/артефакты, не код (в `.gitignore`) |

---

## 📊 Формат Excel

На каждый запуск — один файл `OUT_DIR\OUT_PREFIX_ГГГГ-ММ-ДД_ЧЧ-ММ-СС.xlsx`.

### Лист «Организации»

Колонки (порядок `Settings.HEADERS`):

| № | Заголовок | Примечание |
|---|---|---|
| 1 | Рейтинг | число с 1 знаком (`4,8`), по центру |
| 2 | Количество оценок | integer, по центру; **по этой колонке строки отсортированы по убыванию** |
| 3 | Количество отзывов | integer, по центру |
| 4 | Название | |
| 5 | Адрес | |
| 6 | **Режим работы** | однострочный недельный график (`пн-чт 12:00–00:00; …`), без переноса |
| 7 | Категория 1 | |
| 8 | Сайт | |
| 9 | Телефон 1 | |
| 10 | ID | целое, без E+11 |
| 11 | Индекс | |
| 12 | Долгота | |
| 13 | Широта | |
| 14 | Телефон 2 | |
| 15 | Телефон 3 | |
| 16 | Email 1 | |
| 17 | Email 2 | |
| 18 | Email 3 | |
| 19 | Категория 2 | |
| 20 | Категория 3 | |
| 21 | Особенности | |
| 22 | uri | `ymapsbm1://org?oid=…` |
| 23 | Факс 1 | (Факс 2/3 собираются, но в Excel не выводятся) |
| 24 | Категории (прочие) | |
| 25 | raw_json | сырые данные источника (+ блок `web_enrich` после enrich) |

Оформление: шапка синяя, автофильтр, закреплена первая строка; высота строк — 1 или 2 линии (в зависимости от переноса текста по ширине); колонки `raw_json` и `Режим работы` пишутся в одну строку без переноса.

### Лист «Запрос»

Пары «Параметр → Значение»: `request_time`, `MODE`, `OFFLINE_HTML_INPUT`, `OFFLINE_ENRICH_MODE`, `TEXT`, `LANG`, `CENTER_LON/LAT`, `DIAMETER_KM`, `RESULTS_PER_PAGE`, `MAX_SKIP`, `SLEEP_SEC`, `ENABLE_URI_REQUERY`, `ENABLE_WEB_FALLBACK_FOR_RATING`, `WEB_FORCE_OVERWRITE`, `WEB_MAX_ITEMS`, `SELENIUM_HEADLESS`, `apikey_present`, далее — `bbox`, `api_meta` / `offline_meta` / `selenium_meta` (в т.ч. `scroll` — сколько карточек и за сколько секунд пролистано, `spinner_stuck_rounds`, `end_marker_found`), `enrich_stats` (`uri_requery` и `web`: attempted/success/failed/skipped/errors), `error` (если были), `saved`, `rows`.

---

## 🧪 Тесты

```powershell
.\.venv\Scripts\python.exe -m pytest
# если часть тестов устарела и не импортируется:
.\.venv\Scripts\python.exe -m pytest --continue-on-collection-errors
# один тест:
.\.venv\Scripts\python.exe -m pytest test/test_pipeline.py -k dedup
```

> ⚠️ Часть тестов в репозитории закрепляет старые имена функций (`parse_rating_reviews_from_jsonld`, `parse_web_jsonld_rating`) и падает/не собирается — это не регрессия свежих правок. Остальные (pipeline, excel_writer, utils, cli, yandex_api) — актуальны.

---

## 🛠️ Частые проблемы и решения

| Симптом | Причина | Решение |
|---|---|---|
| `Запрещено хранить параметры конфигурации в .env` | В `.env` положили `MODE`/`TEXT` и т. п. | Оставьте в `.env` только `YM_API_KEY`; остальное — переменные окружения |
| API 403 | Неверный/отключённый ключ | Проверьте `YM_API_KEY`, что `.env` в корне проекта |
| `429 Too Many Requests` | Лимит API | Увеличьте `SLEEP_SEC`, поставьте `WEB_MAX_ITEMS` |
| OFFLINEHTML дал мало / «выдача НЕ пролистана до конца» | HTML сохранён без прокрутки | Пересохраните страницу после прокрутки панели до конца |
| SELENIUM: список «Загрузка...» висит навсегда | Список «залип» (см. раздел про колесо) | Откройте **свежую вкладку** с тем же поиском; не уменьшайте `SELENIUM_SCROLL_STEP_SEC`, не возвращайте JS-прокрутку |
| SELENIUM собрал меньше, чем в списке | Не хватило времени прокрутки | Увеличьте `SELENIUM_SCROLL_MAX_SEC` (600–900 с), дождитесь `end_marker_found: true` в метаданных |
| В «Режим работы» «Открыто до 21:00» вместо графика | `OFFLINE_ENRICH_MODE=NONE`, или `WEB`-запросы упали/не нашли карточку | Включите `OFFLINE_ENRICH_MODE=WEB` (или `APIWEB`); график берётся из карточки организации |
| Chromedriver остался и Chrome завис | Нет `driver.quit()` при аборте | Программа делает `pool.close()` в `finally`; не убивайте Python принудительно во время работы |
| Капча в SELENIUM | Антибот | Решите вручную в окне Chrome и нажмите Enter |

---

## 📁 Лицензия

MIT — см. [LICENSE](LICENSE).

> Код предоставляется «как есть», без гарантий, в ознакомительных и образовательных целях. Ответственность за соблюдение условий сервисов и законов — на пользователе.
