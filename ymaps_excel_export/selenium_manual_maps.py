# -*- coding: utf-8 -*-

from __future__ import annotations

import time
from typing import Any, Dict, List, Optional, Tuple

from .config import Settings
from .models import Company
from .offline_html import build_companies_from_offline_html
from .selenium_pool import SeleniumPool, selenium_is_blocked
from .utils import log, safe_str


def _is_yandex_maps_url(url: str) -> bool:
    u = safe_str(url).lower()
    return ("yandex" in u) and ("/maps" in u or "maps.yandex" in u)


def _safe_input(prompt: str) -> Optional[str]:
    try:
        return input(prompt)
    except EOFError:
        log("[SELENIUM][WARN] input() -> EOFError (нет stdin). Продолжаем без ожидания Enter.")
        return None


def _ensure_maps_tab(driver, url: str) -> Dict[str, Any]:
    meta: Dict[str, Any] = {"found_existing_tab": False, "opened_new_tab": False, "tab_url": ""}

    # 1) найти уже открытую вкладку Я.Карт
    try:
        for h in list(driver.window_handles):
            driver.switch_to.window(h)
            cur = safe_str(driver.current_url)
            if _is_yandex_maps_url(cur):
                meta["found_existing_tab"] = True
                meta["tab_url"] = cur
                return meta
    except Exception:
        pass

    # 2) открыть, если не нашли
    try:
        driver.execute_script("window.open(arguments[0], '_blank');", url)
        time.sleep(0.2)
        driver.switch_to.window(driver.window_handles[-1])
        meta["opened_new_tab"] = True
    except Exception:
        pass

    try:
        driver.get(url)
    except Exception:
        pass

    meta["tab_url"] = safe_str(getattr(driver, "current_url", ""))
    return meta


def _js_bool(driver, script: str) -> bool:
    try:
        return bool(driver.execute_script(script))
    except Exception:
        return False


def _js_int(driver, script: str) -> int:
    try:
        v = driver.execute_script(script)
        return int(v) if v is not None else 0
    except Exception:
        return 0


def _find_scrollable_container_js(list_item_css: str) -> str:
    # Пытаемся найти ближайший скроллящийся контейнер вокруг элемента выдачи.
    return f"""
    (function() {{
      const item = document.querySelector({list_item_css!r});
      if (!item) return document.scrollingElement || document.documentElement;

      let el = item;
      for (let i = 0; i < 16; i++) {{
        if (!el) break;
        const st = window.getComputedStyle(el);
        const oy = (st && st.overflowY) ? st.overflowY : '';
        if (el.scrollHeight > el.clientHeight + 20 && (oy === 'auto' || oy === 'scroll')) {{
          return el;
        }}
        el = el.parentElement;
      }}
      return document.scrollingElement || document.documentElement;
    }})()
    """


def _ensure_front_and_center(driver) -> Tuple[int, int]:
    """
    Поднимает вкладку на передний план и возвращает центр боковой панели
    (viewer-координаты) для колеса.

    Если вкладка «hidden» (пользователь несколько раз переключал вкладки или
    открылась новая около: enrich/карточка), Chrome не доставляет ей события
    колеса через CDP по фиксированным координатам — прокрутка «не подхватывается».
    Поэтому перед колесом вызываем Page.bringToFront и считаем точку внутри
    .scroll__container, а не константу (220, 450): панель может быть свёрнута
    или карта развёрнута на всю ширину.
    """
    try:
        driver.execute_cdp_cmd("Page.bringToFront", {})
    except Exception:
        pass
    try:
        rect = driver.execute_script(
            """
            const el = document.querySelector('.scroll__container') || document.documentElement;
            const r = el.getBoundingClientRect();
            return {x: r.left + Math.min(r.width, 300) / 2, y: r.top + Math.min(r.height, 600) / 2,
                    w: r.width, h: r.height};
            """
        ) or {}
        x = int(rect.get("x") or 220)
        y = int(rect.get("y") or 450)
        if x < 5 or y < 5:
            return 220, 450
        return x, y
    except Exception:
        return 220, 450


def _wheel_scroll(driver, delta_y: int, x: Optional[int] = None, y: Optional[int] = None) -> bool:
    """
    Настоящее событие колеса (trusted) по координатам viewport.
    Важно: JS-прыжки scrollTop (и даже CDP-колесо на прокрутке «в один шаг до дна»)
    на Яндекс.Картах периодически оставляют список в «Загрузка...» навсегда:
    после этого новых запросов /maps/api/search нет, а спиннер висит бесконечно,
    сколько ни жди и ни дёргай list. Медленное колесо (~200-300 px за ~1 с, как
    у человека) в прогонах доходило без единого зависания; поэтому листаем
    только колёсами и ждём, пока спиннер исчезнет, прежде чем крутить дальше.

    Если координаты не заданы — каждый раз вычисляем центр панели и поднимаем
    вкладку на передний план (см. _ensure_front_and_center).
    """
    if x is None or y is None:
        cx, cy = _ensure_front_and_center(driver)
        x = x if x is not None else cx
        y = y if y is not None else cy
    try:
        driver.execute_cdp_cmd(
            "Input.dispatchMouseEvent",
            {"type": "mouseWheel", "x": int(x), "y": int(y), "deltaX": 0, "deltaY": int(delta_y)},
        )
        return True
    except Exception:
        pass
    try:
        from selenium.webdriver.common.actions.action_builder import ActionBuilder
        from selenium.webdriver.common.by import By

        el = driver.find_element(By.CSS_SELECTOR, ".scroll__container")
        ab = ActionBuilder(driver)
        w = ab.add_wheel_input("wheel")
        w.create_scroll(100, 100, 0, int(delta_y), 0, el)
        ab.perform()
        return True
    except Exception:
        return False


def _wheel_fallback_js(driver, scroll_el_js: str) -> None:
    """Fallback, если колесо недоступно: прежний прыжок scrollTop в самый низ."""
    try:
        driver.execute_script(
            f"""
            const el = {scroll_el_js};
            if (el) el.scrollTop = el.scrollHeight;
            """
        )
    except Exception:
        pass


def _scroll_state(driver, st: Settings) -> Dict[str, Any]:
    """Снимок состояния списка: число карточек, спиннер, низ контейнера."""
    scroll_el_js = _find_scrollable_container_js(st.SELENIUM_LIST_ITEM_CSS)
    data = driver.execute_script(
        f"""
        const el = {scroll_el_js};
        return {{
            cnt: document.querySelectorAll({st.SELENIUM_LIST_ITEM_CSS!r}).length,
            doc_h: document.body ? document.body.scrollHeight : 0,
            sc_h: el ? el.scrollHeight : 0,
            sc_top: el ? el.scrollTop : 0,
            sc_ch: el ? el.clientHeight : 0,
            spinner: !!document.querySelector('.search-list-view__spinner'),
            end: !!document.querySelector({st.SELENIUM_END_MARKER_CSS!r}),
        }};
        """
    ) or {}
    return {
        "cnt": int(data.get("cnt") or 0),
        "doc_h": int(data.get("doc_h") or 0),
        "sc_h": int(data.get("sc_h") or 0),
        "sc_top": int(data.get("sc_top") or 0),
        "sc_ch": int(data.get("sc_ch") or 0),
        "spinner": bool(data.get("spinner")),
        "end": bool(data.get("end")),
    }


def _scroll_side_panel_to_end(driver, st: Settings) -> Dict[str, Any]:
    """
    Листает боковую панель до конца колесом мыши, маленькими шагами, и ждёт
    исчезновения «Загрузка...» после каждого шага.

    Почему не JS scrollTop = scrollHeight: при быстром прыжке список часто
    «упирается» — спиннер «Загрузка...» остаётся навсегда, а новых запросов
    к /maps/api/search нет (проверено: 9, 47, 71, 96, 101, 133, 159, 174, 188
    карточек — каждый раз на разном числе, не зависит от объёма/сессии).
    Медленное колесо без долбёжки «пока спиннер» в прогонах давало
    76→149 карточек подряд без единого зависания.
    """
    meta: Dict[str, Any] = {
        "enabled": True,
        "mode": "wheel",
        "loops": 0,
        "stable_rounds": 0,
        "items_before": 0,
        "items_after": 0,
        "end_marker_found": False,
        "stuck_rounds": 0,
        "spinner_wait_sec": 0.0,
        "elapsed_sec": 0.0,
    }

    t0 = time.time()
    scroll_el_js = _find_scrollable_container_js(st.SELENIUM_LIST_ITEM_CSS)

    try:
        s0 = _scroll_state(driver, st)
    except Exception as e:
        meta["error"] = safe_str(e)
        meta["elapsed_sec"] = round(time.time() - t0, 3)
        return meta

    meta["items_before"] = s0["cnt"]
    last_count = s0["cnt"]
    last_height = s0["doc_h"]

    max_sec = float(st.SELENIUM_SCROLL_MAX_SEC)
    step_sec = float(st.SELENIUM_SCROLL_STEP_SEC)
    if step_sec <= 0:
        step_sec = 1.0
    step_px = int(getattr(st, "SELENIUM_SCROLL_STEP_PX", 220))
    if step_px <= 0:
        step_px = 220

    # «Нет роста»: раньше выходили через 8-12 секунд без роста — на реальной
    # выдаче (70 карточек, 30 с) это оказалось слишком рано: список ещё цел,
    # просто порция догружается дольше. Теперь ждём до quiet_for_break (по
    # умолчанию 300 с), но при этом на месте не сидим: сдвигаем колесо вверх
    # на шаг и обратно вниз, чтобы разбудить догрузку; выходим только когда
    # маркер конца списка найден или время max_sec вышло.
    quiet_for_break = float(getattr(st, "SELENIUM_SCROLL_QUIET_BREAK_SEC", 300.0))
    if quiet_for_break <= 0:
        quiet_for_break = 300.0

    stable = 0
    last_grow_at = time.time()
    empty_wheels = 0
    spinner_hang_limit = float(getattr(st, "SELENIUM_SCROLL_SPINNER_HANG_SEC", 25.0))
    spinner_wait_started: Optional[float] = None
    last_spinner_wait = 0.0
    ndg_rev_wait = 0.0
    last_rev_log = -1e9
    grew_at_least_once = False

    while time.time() - t0 < max_sec:
        meta["loops"] += 1

        # “конец списка” (маркер как в offline_html эвристике)
        try:
            if _js_bool(driver, f"return !!document.querySelector({st.SELENIUM_END_MARKER_CSS!r});"):
                meta["end_marker_found"] = True
                break
        except Exception:
            break

        try:
            s = _scroll_state(driver, st)
        except Exception as e:
            meta["error"] = safe_str(e)
            break

        if s["end"]:
            meta["end_marker_found"] = True
            break

        grew = (s["cnt"] > last_count) or (s["doc_h"] > last_height)
        if grew:
            stable = 0
            grew_at_least_once = True
            last_grow_at = time.time()
            ndg_rev_wait = 0.0
            last_count = max(last_count, s["cnt"])
            last_height = max(last_height, s["doc_h"])
        else:
            ndg_rev_wait = time.time() - last_grow_at
            meta["no_growth_sec"] = round(ndg_rev_wait, 1)

        # Спиннер: не крутим колесо, пока виден «Загрузка...» — ждём, пока
        # страница сама подгрузит и уберёт его.
        if s["spinner"]:
            if spinner_wait_started is None:
                spinner_wait_started = time.time()
            waited = time.time() - spinner_wait_started
            if waited - last_spinner_wait >= 5.0:
                last_spinner_wait = waited
                meta["spinner_wait_sec"] = round(meta["spinner_wait_sec"] + 5.0, 1)
                log(f"[SELENIUM] ждём загрузку ({waited:.0f}s), карточек: {s['cnt']}")
            if waited >= spinner_hang_limit:
                # Спиннер висит дольше лимита — это терминальное состояние
                # «Загрузка...» (новых запросов нет). Вышли из цикла сразу,
                # оставив всё, что уже собрано: пользователь догрузит вручную.
                meta["spinner_hang"] = True
                meta["spinner_hang_at"] = s["cnt"]
                log(
                    f"[SELENIUM] спиннер «Загрузка...» не снимается {waited:.0f}s при {s['cnt']} карточках — "
                    "останавливаем прокрутку (собранное сохраним)"
                )
                break
            time.sleep(0.4)
            continue
        else:
            spinner_wait_started = None
            last_spinner_wait = 0.0

        # Контейнер уже в самом низу с прошлого колеса — не крутим его лишний раз,
        # чтобы не слать пустые скроллы; но раз в пару секунд всё же пробуем
        # колесо и «вверх-вниз», если долго нет роста — так выдача догружается,
        # если застряла без спиннера.
        at_bottom = (
            s["sc_h"] > 0
            and s["sc_ch"] > 0
            and (s["sc_top"] + s["sc_ch"]) >= s["sc_h"] - 60
        )
        if at_bottom and ndg_rev_wait < 2.0:
            empty_wheels += 1
            time.sleep(max(0.4, step_sec * 0.5))
            if time.time() - last_grow_at >= quiet_for_break and grew_at_least_once:
                break
            continue

        # Если долго нет роста — на каждом шаге две попытки «разбудить»:
        # сначала шаг колесом вниз, через 2 секунды без спиннера — вверх-вниз.
        if ndg_rev_wait >= 7.0 and (time.time() - last_rev_log) >= 5.0:
            last_rev_log = time.time()
            meta["wake_rounds"] = int(meta.get("wake_rounds", 0)) + 1
            if meta["wake_rounds"] % 1 == 0:
                log(
                    f"[SELENIUM] нет роста {ndg_rev_wait:.0f}s (карточек: {s['cnt']}), "
                    "пробую сдвинуть вверх-вниз"
                )

        # Колесо: маленький шаг (~220 px) за ~1 с.
        if not _wheel_scroll(driver, step_px):
            meta["mode"] = "js-fallback"
            _wheel_fallback_js(driver, scroll_el_js)
        time.sleep(step_sec)
        empty_wheels += 1

        if ndg_rev_wait >= 7.0:
            _wheel_scroll(driver, -step_px)
            time.sleep(max(0.25, step_sec * 0.4))
            _wheel_scroll(driver, step_px)
            time.sleep(max(0.25, step_sec * 0.4))

        if time.time() - last_grow_at >= quiet_for_break and grew_at_least_once:
            break

    try:
        meta["items_after"] = int(
            _js_int(driver, f"return document.querySelectorAll({st.SELENIUM_LIST_ITEM_CSS!r}).length;")
        )
    except Exception:
        meta["items_after"] = 0
    meta["elapsed_sec"] = round(time.time() - t0, 3)
    try:
        meta["end_marker_found"] = bool(
            meta["end_marker_found"]
            or _js_bool(driver, f"return !!document.querySelector({st.SELENIUM_END_MARKER_CSS!r});")
        )
    except Exception:
        pass
    return meta


def collect_companies_from_selenium_live_maps(st: Settings) -> Tuple[List[Company], Dict[str, Any], str]:
    request_meta: Dict[str, Any] = {"mode": "SELENIUM", "start_url": st.SELENIUM_START_URL}

    pool = SeleniumPool(st, keep_chrome_open=bool(st.SELENIUM_KEEP_CHROME_OPEN))

    try:
        pool.ensure()
        assert pool.driver is not None
        driver = pool.driver

        request_meta["maps_tab"] = _ensure_maps_tab(driver, st.SELENIUM_START_URL)
        time.sleep(float(st.SELENIUM_PAGE_WAIT_SEC))

        if selenium_is_blocked(driver):
            log(f"[SELENIUM] challenge on {safe_str(driver.current_url)}")
            _safe_input("[SELENIUM] Решите проверку в окне Chrome и нажмите Enter...")
            time.sleep(1.0)
            if selenium_is_blocked(driver):
                return [], {**request_meta, "error": "challenge_still_present"}, "challenge_still_present"

        auto_scroll_choice: Optional[bool] = None
        if st.SELENIUM_WAIT_FOR_ENTER:
            # Автоскролл: можно выбрать тут же, после настройки зоны/фильтров,
            # чтобы не листать список вручную до Enter.
            ans = _safe_input(
                "[SELENIUM] Откройте Яндекс.Карты, выполните поиск, выберите зону/фильтры.\n"
                "Автоматически пролистать список до конца? [Y/n]: "
            )
            if ans is not None:
                auto_scroll_choice = ans.strip().lower() in ("", "y", "yes", "д", "да")
                if auto_scroll_choice:
                    request_meta["auto_scroll"] = True
                    request_meta["scroll"] = _scroll_side_panel_to_end(driver, st)
                else:
                    request_meta["auto_scroll"] = False

            _safe_input(
                "[SELENIUM] Убедитесь, что выбран нужный список (зона/фильтры/сортировка).\n"
                "Когда будете готовы — нажмите Enter для выгрузки..."
            )

        # ВАЖНО: после Enter НЕ прокручиваем повторно — сразу собираем то, что есть
        # в списке. Если автоскролл не запускался (не было вопроса / выбрали n),
        # прокручиваем один раз; если автоскролл уже был — просто берём page_source.
        if st.SELENIUM_SCROLL_TO_END and not auto_scroll_choice:
            request_meta["scroll"] = _scroll_side_panel_to_end(driver, st)
        elif not st.SELENIUM_SCROLL_TO_END:
            request_meta["scroll"] = {"enabled": False}

        html = driver.page_source or ""
        companies, parse_meta = build_companies_from_offline_html(html, source_name="SELENIUM_LIVE")
        request_meta["parse"] = parse_meta
        request_meta["rows_initial"] = len(companies)

        # ВАЖНО: сам Chrome/вкладку не закрываем (по требованию пользователя).
        # SeleniumPool.close() при keep_chrome_open=True лишь завершает
        # WebDriver-сессию (driver.quit()), но НЕ закрывает Chrome — окно
        # остаётся открытым и готовым к следующему запуску.
        return companies, request_meta, ""

    except Exception as e:
        request_meta["error"] = safe_str(e)
        return [], request_meta, safe_str(e)

    finally:
        # Всегда завершаем WebDriver-сессию, иначе chromedriver останется жить
        # и на следующем запуске два драйвера начнут конфликтовать за один Chrome.
        pool.close()