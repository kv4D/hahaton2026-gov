"""Геопространственное ядро для интерактивной карты межмуниципальных маршрутов Красноярского края.

Самопроверяемый 4-ступенчатый пайплайн:
1. Извлечение якорных терминалов (из col[2] Реестра) и очищенных промежуточных населённых пунктов (из col[3],
   без ложных срабатываний на «поворот на...», «съезд на...», «аэропорт»).
2. Географическая дизамбигуация одноимённых сёл (мульти-кандидатный справочник + Nominatim API
   в границах Красноярского края + фильтр эллипса/монотонности).
3. Маршрутизация по реальным автодорогам через FOSSGIS OSRM (routing.openstreetmap.de/routed-car)
   с привязкой узлов к трассе (snap-to-road) и авто-сверкой дорожного километража с length_km из Реестра
   (при обнаружении крюка спорная промежуточная точка автоматически исключается).
4. Кэширование геометрии по stops_hash в SQLite (таблица Route) + стартовый верифицированный seed-кэш
   route_geometries_seed.json (мгновенная загрузка и работа оффлайн; новые рейсы достраиваются автоматически).
"""

from __future__ import annotations

import hashlib
import json
import logging
import math
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import defaultdict
from pathlib import Path
from typing import Any

from sqlmodel import Session, select

from ..models import (
    Carrier,
    CarrierCase,
    InspectionRun,
    Route,
    RouteAssessment,
    parse_day_list,
)

logger = logging.getLogger(__name__)

SEED_CACHE_PATH = Path(__file__).resolve().parent / "route_geometries_seed.json"
VALHALLA_ROUTE_URL = "https://valhalla1.openstreetmap.de/route"
OSRM_BASE_URL = "https://routing.openstreetmap.de/routed-car/route/v1/driving"
NOMINATIM_SEARCH_URL = "https://nominatim.openstreetmap.org/search"
HTTP_USER_AGENT = "MintransKND-Krasnoyarsk/1.0"

# Верифицированные координаты (lat, lon) населённых пунктов Красноярского края.
# Одноимённые сёла хранят СПИСОК кандидатов – алгоритм автоматически выбирает правильный по коридору маршрута!
KRASNOYARSK_PLACES: dict[str, list[tuple[float, float]]] = {
    # Главные транспортные узлы Красноярска
    "красноярск": [(56.0153, 92.8932)],
    "красноярск автовокзал": [(56.0381, 92.9056)],
    "красноярск восточный": [(56.0174, 93.0258)],
    "красноярск жд вокзал": [(56.0108, 92.8286)],
    # Все конечные пункты 56 нерегулируемых маршрутов (координаты сверены по OSM/Nominatim)
    "абан": [(56.6767, 96.0678)],
    "агинское": [(55.2528, 94.9017)],
    "ачинск": [(56.2694, 90.4993)],
    "боготол": [(56.2072, 89.5275)],
    "богучаны": [(58.3814, 97.4531)],
    "большая мурта": [(56.8858, 93.1536)],
    "бородино": [(55.9089, 94.8925)],
    "енисейск": [(58.4497, 92.1703)],
    "железногорск": [(56.2511, 93.5325)],
    "заозерный": [(55.9675, 94.7031)],
    "зеленогорск": [(56.1128, 94.5964)],
    "зыково": [(55.9592, 93.1558)],
    "иланский": [(56.2389, 96.0631)],
    "ирбейское": [(55.6425, 95.4489)],
    "канск": [(56.2017, 95.7175)],
    "кодинск": [(58.6056, 99.1806)],
    "кононово": [(56.4050, 93.1533)],
    "красноярское загорье": [(55.1255, 91.5038)],
    "мостовское": [(56.76074, 92.75131)],
    "мотыгино": [(58.1831, 94.6897)],
    "назарово": [(56.0061, 90.3914)],
    "нижний ингаш": [(56.1972, 96.5269)],
    "нижняя пойма": [(56.1614, 97.2067)],
    "новобирилюссы": [(56.9497, 90.6669)],
    "павловщина": [(56.4478, 93.2614)],
    "партизанское": [(55.4981, 94.3961)],
    "пировское": [(57.6242, 92.2669)],
    "преображенский": [(56.1112, 90.6594)],
    "раздолинск": [(58.4319, 94.6775)],
    "сухобузимское": [(56.4989, 93.2750)],
    "тасеево": [(57.2169, 94.8978)],
    "тюхтет": [(56.5394, 89.3075)],
    "ужур": [(55.3089, 89.8264)],
    "шалинское": [(55.7169, 93.7503)],
    "шарыпово": [(55.5378, 89.1819)],
    # Промежуточные населённые пункты (включая мульти-кандидаты для одноимённых сёл!)
    "абалаково": [(58.1178, 92.5419)],
    "атаманово": [(56.3736, 93.6292)],
    "базаиха": [(55.9839, 92.9897)],
    "балахта": [(55.3789, 91.6019)],
    "бартат": [(56.7167, 93.3683)],
    "белый яр": [(56.2442, 90.8756)],
    "березовка": [
        (56.0267, 93.1061),  # п. Берёзовка под Красноярском
        (56.8542, 90.6310),  # д. Берёзовка (Бирилюсский р-н)
        (56.1850, 95.3200),  # с. Берёзовка (Канский/Большеулуйский)
    ],
    "березовское": [(55.5950, 89.1886)],
    "большая уря": [(56.1231, 95.3672)],
    "большой кантат": [(56.7625, 93.2764)],
    "большой кемчуг": [(56.1353, 91.5736)],
    "большой улуй": [(56.6525, 90.5678)],
    "верхний ингаш": [(56.1978, 96.4408)],
    "верхняя уря": [(56.0853, 95.2117)],
    "вознесенка": [(56.0131, 93.3567)],
    "галанино": [(57.5308, 93.2758)],
    "громадск": [(55.8628, 94.4556)],
    "двуречное": [(56.0169, 94.3983)],
    "дзержинское": [(56.8350, 95.2244)],
    "дивногорск": [(55.9578, 92.3786)],
    "дрокино": [(56.0686, 92.7106)],
    "емельяново": [(56.1667, 92.6778)],
    "казачинское": [(57.6975, 93.2797)],
    "камарчага": [(55.8261, 93.5536)],
    "карабула": [(57.8781, 97.6908)],
    "каргино": [(58.0156, 92.7161)],
    "козулька": [(56.1664, 91.4258)],
    "красная сопка": [(55.6611, 90.1072)],
    "критово": [(56.1700, 89.9478)],
    "крутояр": [(55.5653, 90.0689)],
    "кускун": [(55.9806, 93.6094)],
    "лесосибирск": [(58.2358, 92.4828)],
    "малая кускунка": [(56.0003, 93.4956)],
    "малый кемчуг": [(56.1200, 91.9389)],
    "мингуль": [(56.5125, 93.1494)],
    "миндерла": [(56.3519, 92.9522)],
    "невонка": [(58.5944, 97.6308)],
    "новая солянка": [(55.9739, 95.1536)],
    "новоангарск": [(58.1492, 94.1569)],
    "новокаргино": [(57.9347, 92.8744)],
    "новониколаевка": [
        (56.2450, 96.2650),  # Иланский р-н
        (55.7750, 89.9100),  # Назаровский/Шарыповский коридор
        (55.6220, 94.2830),  # Партизанский/Уярский коридор
    ],
    "новопятницкое": [(55.8878, 94.1578)],
    "новохайский": [(58.0239, 97.7058)],
    "новочернореченский": [(56.2669, 91.0872)],
    "первоманск": [(55.8758, 93.5044)],
    "переясловка": [(55.8539, 94.5736)],
    "рыбное": [
        (55.9089, 94.6431),  # с. Рыбное (Рыбинский р-н, трасса Р-255)
        (58.1889, 94.1972),  # с. Рыбное (Мотыгинский р-н, на Ангаре!)
    ],
    "саянский": [(55.5739, 94.8639)],
    "сосновый": [
        (56.1533, 93.3683),
        (56.5650, 90.5200),  # Большеулуйский р-н
    ],
    "стрелка": [(58.0750, 93.0258)],
    "таежный": [(58.1333, 97.8167)],
    "тарутино": [(56.2194, 90.8225)],
    "таскино": [(56.2478, 92.9686)],
    "творогово": [(56.1103, 92.6908)],
    "тертеж": [(55.9447, 93.6436)],
    "тины": [(56.1853, 96.8178)],
    "толстихино": [(55.8492, 94.0419)],
    "унер": [(55.2908, 94.5572)],
    "усть-тунгуска": [(58.0964, 93.3792)],
    "устьянск": [(56.4258, 95.9511)],
    "уяр": [(55.8136, 94.3164)],
    "чунояр": [(57.4461, 97.3264)],
    "шила": [(56.5917, 93.3208)],
}

PLACE_ALIASES: dict[str, str] = {
    "санаторий красноярское загорье": "красноярское загорье",
    "загорье": "красноярское загорье",
    "железногорск кпп": "железногорск",
}

# Слова-индикаторы «транзитного ориентира» (не реальный заезд в сам населённый пункт)
STOP_IGNORE_RE = re.compile(
    r"\b(?:поворот|съезд|развилк|перекрест|аэропорт|кпп|сад[ыов]|с/о|снт|днт)\b",
    flags=re.IGNORECASE,
)

# Память кэша Nominatim в рамках процесса + ленивая загрузка seed-кэша
_NOMINATIM_CACHE: dict[str, list[tuple[float, float]]] = {}
_SEED_CACHE: dict[str, dict[str, Any]] | None = None
_LAST_NOMINATIM_TS = 0.0
_LAST_OSRM_TS = 0.0


def _load_seed_cache() -> dict[str, dict[str, Any]]:
    global _SEED_CACHE
    if _SEED_CACHE is None:
        if SEED_CACHE_PATH.is_file():
            try:
                _SEED_CACHE = json.loads(SEED_CACHE_PATH.read_text(encoding="utf-8"))
            except Exception:
                _SEED_CACHE = {}
        else:
            _SEED_CACHE = {}
    return _SEED_CACHE


def compute_stops_hash(route_name: str, stops_raw: str | None, length_km: float | None) -> str:
    """Вычисляет детерминированный SHA-256 ключ схемы маршрута (не зависит от ИП/владельца)."""
    payload = f"{route_name.strip()}|{(stops_raw or '').strip()}|{length_km or ''}"
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()[:24]


def _haversine_km(a: tuple[float, float], b: tuple[float, float]) -> float:
    r = 6371.0
    lat1, lon1 = math.radians(a[0]), math.radians(a[1])
    lat2, lon2 = math.radians(b[0]), math.radians(b[1])
    dlat = lat2 - lat1
    dlon = lon2 - lon1
    h = math.sin(dlat / 2) ** 2 + math.cos(lat1) * math.cos(lat2) * math.sin(dlon / 2) ** 2
    return 2 * r * math.asin(min(1.0, math.sqrt(h)))


def _norm_place(raw: str) -> str:
    text = raw.lower().replace("ё", "е")
    text = re.sub(r"[«»\"'()]", " ", text)
    text = re.sub(
        r"\b(?:город|поселок|посёлок|село|деревня|станция|санаторий|пгт|р\.п\.|п\.г\.т\.|г\.|с\.|п\.|д\.|ст\.)\s*",
        " ",
        text,
    )
    text = re.sub(r"\s+", " ", text).strip(" ,.-:;")
    return PLACE_ALIASES.get(text, text)


def parse_length_km(raw: Any) -> float | None:
    """Извлекает протяжённость маршрута в километрах из ячейки col[5] Реестра."""
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return round(float(raw), 1)
    m = re.search(r"(\d+(?:[.,]\d+)?)", str(raw))
    if not m:
        return None
    try:
        return round(float(m.group(1).replace(",", ".")), 1)
    except ValueError:
        return None


def extract_forward_stops(stops_raw: str | None) -> list[str]:
    """Извлекает упорядоченный список остановок прямого направления из col[3] Реестра."""
    if not stops_raw:
        return []
    text = stops_raw.replace("\xa0", " ")
    fwd = re.split(r"в\s+обратном\s+направлении\s*:", text, maxsplit=1, flags=re.IGNORECASE)[0]
    fwd = re.sub(r"в\s+прямом\s+направлении\s*:", "", fwd, flags=re.IGNORECASE)
    fwd = re.split(r"\n\s*\n\s*\n", fwd.strip())[0]
    raw_items = re.split(r"\s+[––-]\s+", re.sub(r"\s+", " ", fwd).strip())
    return [item.strip(" ;,.") for item in raw_items if item.strip(" ;,.")]


def _geocode_nominatim_candidates(place_name: str) -> list[tuple[float, float]]:
    """Запрашивает до 5 кандидатов координат населённого пункта в Красноярском крае через Nominatim."""
    global _LAST_NOMINATIM_TS
    key = _norm_place(place_name)
    if not key:
        return []
    if key in KRASNOYARSK_PLACES:
        return KRASNOYARSK_PLACES[key]
    if key in _NOMINATIM_CACHE:
        return _NOMINATIM_CACHE[key]

    # Уважаем rate-limit публичного Nominatim (1 req/sec)
    elapsed = time.monotonic() - _LAST_NOMINATIM_TS
    if elapsed < 1.05:
        time.sleep(1.05 - elapsed)

    params = urllib.parse.urlencode(
        {
            "q": f"{place_name}, Красноярский край, Россия",
            "format": "json",
            "limit": "5",
            "viewbox": "84.0,62.0,104.0,51.5",
            "bounded": "1",
        }
    )
    req = urllib.request.Request(
        f"{NOMINATIM_SEARCH_URL}?{params}",
        headers={"User-Agent": HTTP_USER_AGENT},
    )
    coords: list[tuple[float, float]] = []
    try:
        _LAST_NOMINATIM_TS = time.monotonic()
        with urllib.request.urlopen(req, timeout=8) as resp:
            items = json.loads(resp.read().decode("utf-8"))
        for item in items:
            lat = float(item["lat"])
            lon = float(item["lon"])
            if 51.5 <= lat <= 63.0 and 84.0 <= lon <= 104.0:
                coords.append((round(lat, 5), round(lon, 5)))
    except Exception as exc:
        logger.warning("Nominatim не смог геокодировать '%s': %s", place_name, exc)

    _NOMINATIM_CACHE[key] = coords
    return coords


def _resolve_place_candidates(
    raw_name: str,
    *,
    allow_network: bool = False,
) -> tuple[str, list[tuple[float, float]]]:
    """Возвращает (ключ, список кандидатов координат) из словаря или Nominatim."""
    key = _norm_place(raw_name)
    if key in KRASNOYARSK_PLACES:
        return key, KRASNOYARSK_PLACES[key]
    if allow_network:
        cands = _geocode_nominatim_candidates(raw_name)
        if cands:
            return key, cands
    return key, []


def _extract_anchor_terminals(
    route_name: str,
    stops: list[str],
    *,
    allow_network: bool = False,
) -> list[dict[str, Any]]:
    """Извлекает якорные конечные (и явные промежуточные из названия) пункты маршрута."""
    parts = [p.strip() for p in re.split(r"\s*[––-]\s*", route_name or "") if p.strip()]
    anchors: list[dict[str, Any]] = []

    first_stop_low = (stops[0] if stops else "").lower()
    last_stop_low = (stops[-1] if stops else "").lower()

    for idx, part in enumerate(parts):
        clean = re.sub(r"\([^)]*\)", "", part).strip()
        key = _norm_place(clean)
        if key == "красноярск":
            low_ctx = f"{part.lower()} {first_stop_low if idx == 0 else (last_stop_low if idx == len(parts) - 1 else '')}"
            if "восточн" in low_ctx and "междугород" not in low_ctx and "аэровокзал" not in low_ctx:
                key = "красноярск восточный"
            elif "железнодорож" in low_ctx or "ж/д" in low_ctx:
                key = "красноярск жд вокзал"
            else:
                key = "красноярск автовокзал"
        _, cands = _resolve_place_candidates(key, allow_network=allow_network)
        if cands:
            anchors.append(
                {
                    "name": part,
                    "key": key,
                    "lat": cands[0][0],
                    "lon": cands[0][1],
                    "is_anchor": True,
                }
            )
    return anchors


def _extract_settlement_from_stop(stop: str) -> tuple[str, str] | None:
    """Извлекает (подпись, нормализованный_ключ) только если остановка – реальный населённый пункт."""
    if STOP_IGNORE_RE.search(stop):
        return None
    # Берём часть до первой скобки/двоеточия, чтобы не матчить пояснения в скобках
    head = stop.split("(")[0].split(":")[0].strip(" ,;.")
    if not head:
        return None

    # Явный префикс населённого пункта в начале остановки: «с. Галанино», «п. Казачинское», «г. Канск»
    m = re.match(
        r"^(?:г|с|п|д|ст|пгт|р\.п|п\.г\.т|город|село|поселок|посёлок|деревня)\.?\s+([А-ЯЁ][а-яёА-ЯЁ\-]+(?:\s+[А-ЯЁ][а-яё\-]+)?)",
        head,
        flags=re.IGNORECASE,
    )
    if m:
        place_raw = m.group(1).strip(" ,.")
        key = _norm_place(place_raw)
        if key and key != "красноярск":
            return head, key

    # Или прямое совпадение очищенной головной части с известным крупным пунктом
    key_head = _norm_place(head)
    if key_head in KRASNOYARSK_PLACES and key_head != "красноярск":
        return head, key_head
    return None


def _pick_best_candidate_in_corridor(
    cands: list[tuple[float, float]],
    prev_pt: tuple[float, float],
    target_pt: tuple[float, float],
    total_budget_km: float,
    anchor_start: tuple[float, float],
    anchor_end: tuple[float, float],
) -> tuple[float, float] | None:
    """Выбирает кандидата из одноимённых сёл, лежащего строго в коридоре без «телепортов» и откатов."""
    if not cands:
        return None
    direct_leg = _haversine_km(prev_pt, target_pt)
    best: tuple[float, float] | None = None
    best_cost = float("inf")

    for pt in cands:
        # 1. Точка должна находиться внутри эллипса между началом и концом маршрута
        ellipse_dist = _haversine_km(anchor_start, pt) + _haversine_km(pt, anchor_end)
        if ellipse_dist > total_budget_km:
            continue
        # 2. Не должна откатываться далеко назад от цели относительно предыдущей точки
        d_prev = _haversine_km(prev_pt, pt)
        d_target = _haversine_km(pt, target_pt)
        if d_prev < 2.0 or d_target < 2.0:
            continue
        if d_target > direct_leg + 25.0:
            continue
        detour = (d_prev + d_target) - direct_leg
        if detour > max(55.0, direct_leg * 0.45):
            continue
        if detour < best_cost:
            best_cost = detour
            best = pt
    return best


def extract_route_waypoints(
    route_name: str,
    stops_raw: str | None,
    *,
    length_km: float | None = None,
    allow_network: bool = False,
) -> list[dict[str, Any]]:
    """Строит очищенную, географически валидную цепочку опорных узлов маршрута (без омонимических скачков)."""
    stops = extract_forward_stops(stops_raw)
    anchors = _extract_anchor_terminals(route_name, stops, allow_network=allow_network)
    if len(anchors) < 2:
        return anchors

    anchor_start = (anchors[0]["lat"], anchors[0]["lon"])
    anchor_end = (anchors[-1]["lat"], anchors[-1]["lon"])
    straight_total = _haversine_km(anchor_start, anchor_end)
    budget_km = max(
        straight_total * 1.45 + 35.0,
        (length_km * 1.08) if length_km else 0.0,
    )

    anchor_keys = {a["key"].split()[0] for a in anchors}
    raw_intermediates: list[tuple[str, str, list[tuple[float, float]]]] = []
    seen_keys: set[str] = set()

    for stop in stops[1:-1]:
        extracted = _extract_settlement_from_stop(stop)
        if not extracted:
            continue
        label, key = extracted
        base_key = key.split()[0]
        # Запрещаем повтор конечного/якорного города в середине (исправляет петли 519, 565 и т.п.)
        if key in seen_keys or base_key in anchor_keys:
            continue
        # Для промежуточных сёл используем проверенный локальный справочник узлов (OSRM сам ведёт по трассе
        # через все мелкие деревни; Nominatim нужен для новых конечных терминалов в _extract_anchor_terminals!)
        if key in KRASNOYARSK_PLACES:
            cands = KRASNOYARSK_PLACES[key]
        else:
            continue
        if cands:
            seen_keys.add(key)
            raw_intermediates.append((label, key, cands))

    # Разбираем промежуточные точки по сегментам между якорями (обычно 1 сегмент A -> B, иногда A -> B -> C)
    result: list[dict[str, Any]] = [anchors[0]]
    cur_pt = anchor_start
    end_idx = 1

    for label, key, cands in raw_intermediates:
        target_anchor = anchors[end_idx]
        target_pt = (target_anchor["lat"], target_anchor["lon"])

        # Если многосегментный маршрут (например, Агинское -> Партизанское -> Красноярск)
        # и мы приблизились ко 2-му якорю, переключаемся на следующий сегмент
        if end_idx < len(anchors) - 1 and _haversine_km(cur_pt, target_pt) < 25.0:
            result.append(target_anchor)
            cur_pt = target_pt
            end_idx += 1
            target_anchor = anchors[end_idx]
            target_pt = (target_anchor["lat"], target_anchor["lon"])

        chosen = _pick_best_candidate_in_corridor(
            cands,
            cur_pt,
            target_pt,
            budget_km,
            anchor_start,
            anchor_end,
        )
        if chosen is not None:
            result.append(
                {
                    "name": label,
                    "key": key,
                    "lat": chosen[0],
                    "lon": chosen[1],
                    "is_anchor": False,
                }
            )
            cur_pt = chosen

    # Добавляем оставшиеся якоря (промежуточный и конечный)
    for rem in anchors[end_idx:]:
        result.append(rem)

    # Ограничиваем число промежуточных точек до 10 равномерных (OSRM сам ведёт по реальной трассе)
    if len(result) > 12:
        mids = result[1:-1]
        step = len(mids) / 10.0
        sampled = [mids[int(i * step)] for i in range(10)]
        result = [result[0], *sampled, result[-1]]

    return result


def _simplify_polyline(coords: list[list[float]], tolerance: float = 0.0008) -> list[list[float]]:
    """Упрощает плотную дорожную полилинию OSRM алгоритмом Дугласа–Пекера (сохраняя все изгибы трасс)."""
    if len(coords) <= 3:
        return coords

    def _perp_dist(pt: list[float], a: list[float], b: list[float]) -> float:
        dx = b[0] - a[0]
        dy = b[1] - a[1]
        if dx == 0 and dy == 0:
            return math.hypot(pt[0] - a[0], pt[1] - a[1])
        t = ((pt[0] - a[0]) * dx + (pt[1] - a[1]) * dy) / (dx * dx + dy * dy)
        t = max(0.0, min(1.0, t))
        return math.hypot(pt[0] - (a[0] + t * dx), pt[1] - (a[1] + t * dy))

    stack: list[tuple[int, int]] = [(0, len(coords) - 1)]
    keep = [False] * len(coords)
    keep[0] = True
    keep[-1] = True

    while stack:
        start, end = stack.pop()
        max_d = -1.0
        max_idx = -1
        for i in range(start + 1, end):
            d = _perp_dist(coords[i], coords[start], coords[end])
            if d > max_d:
                max_d = d
                max_idx = i
        if max_d > tolerance and max_idx != -1:
            keep[max_idx] = True
            stack.append((start, max_idx))
            stack.append((max_idx, end))

    return [pt for pt, flag in zip(coords, keep) if flag]


def _decode_polyline6(encoded: str, precision: int = 6) -> list[list[float]]:
    """Декодирует компактную дорожную полилинию Valhalla (polyline6) в список [[lat, lon], ...]."""
    factor = 10**precision
    coords: list[list[float]] = []
    index = 0
    lat = 0
    lon = 0
    n = len(encoded)
    while index < n:
        for is_lon in (False, True):
            shift = 0
            result = 0
            while index < n:
                b = ord(encoded[index]) - 63
                index += 1
                result |= (b & 0x1F) << shift
                shift += 5
                if b < 0x20:
                    break
            delta = ~(result >> 1) if (result & 1) else (result >> 1)
            if is_lon:
                lon += delta
            else:
                lat += delta
        coords.append([round(lat / factor, 5), round(lon / factor, 5)])
    return coords


def _query_valhalla_bus_road(
    waypoints: list[dict[str, Any]],
    *,
    timeout: float = 15.0,
) -> tuple[list[list[float]], list[dict[str, Any]], float] | None:
    """Строит автобусный маршрут по реальным дорогам через Valhalla (costing='bus', без API-ключа)."""
    global _LAST_OSRM_TS
    if len(waypoints) < 2:
        return None

    locations = []
    for idx, wp in enumerate(waypoints):
        loc: dict[str, Any] = {
            "lat": round(float(wp["lat"]), 5),
            "lon": round(float(wp["lon"]), 5),
            "type": "break" if idx in (0, len(waypoints) - 1) else "via",
            "radius": 4000,
        }
        locations.append(loc)

    payload = json.dumps(
        {
            "locations": locations,
            "costing": "bus",
            "costing_options": {"bus": {"use_ferry": 1.0}},
            "units": "kilometers",
            "directions_options": {"language": "ru-RU"},
        }
    ).encode("utf-8")

    for attempt in range(3):
        elapsed = time.monotonic() - _LAST_OSRM_TS
        if elapsed < 1.1:
            time.sleep(1.1 - elapsed)
        req = urllib.request.Request(
            VALHALLA_ROUTE_URL,
            data=payload,
            headers={
                "Content-Type": "application/json",
                "User-Agent": HTTP_USER_AGENT,
            },
        )
        try:
            _LAST_OSRM_TS = time.monotonic()
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            trip = data.get("trip")
            if not trip or not trip.get("legs"):
                return None

            full_coords: list[list[float]] = []
            for leg in trip["legs"]:
                leg_pts = _decode_polyline6(leg["shape"], precision=6)
                if full_coords and leg_pts:
                    leg_pts = leg_pts[1:]
                full_coords.extend(leg_pts)

            simplified = _simplify_polyline(full_coords, tolerance=0.0007)
            dist_km = round(float(trip["summary"]["length"]), 1)

            # Привязываем каждый узел к ближайшей точке реальной дорожной линии (snap-to-road)
            snapped_wps: list[dict[str, Any]] = []
            for wp in waypoints:
                if simplified:
                    nearest = min(
                        simplified,
                        key=lambda pt: (pt[0] - wp["lat"]) ** 2 + (pt[1] - wp["lon"]) ** 2,
                    )
                    snapped_wps.append(
                        {
                            "name": wp["name"],
                            "key": wp["key"],
                            "lat": nearest[0],
                            "lon": nearest[1],
                        }
                    )
                else:
                    snapped_wps.append(
                        {
                            "name": wp["name"],
                            "key": wp["key"],
                            "lat": wp["lat"],
                            "lon": wp["lon"],
                        }
                    )
            return simplified, snapped_wps, dist_km
        except urllib.error.HTTPError as exc:
            if exc.code in (429, 502, 503, 504) and attempt < 2:
                time.sleep(2.5 * (attempt + 1))
                continue
            logger.warning("Valhalla HTTP %s для маршрута: %s", exc.code, exc)
            return None
        except Exception as exc:
            logger.warning("Valhalla ошибка маршрутизации: %s", exc)
            return None
    return None


def _query_osrm_road(
    waypoints: list[dict[str, Any]],
    *,
    timeout: float = 12.0,
) -> tuple[list[list[float]], list[dict[str, Any]], float] | None:
    """Строит маршрут по реальным автодорогам: сначала Valhalla (bus), при сбое – FOSSGIS OSRM."""
    valhalla_res = _query_valhalla_bus_road(waypoints, timeout=timeout)
    if valhalla_res is not None:
        return valhalla_res

    global _LAST_OSRM_TS
    if len(waypoints) < 2:
        return None
    coords_param = ";".join(f"{wp['lon']:.5f},{wp['lat']:.5f}" for wp in waypoints)
    url = f"{OSRM_BASE_URL}/{coords_param}?overview=simplified&geometries=geojson"

    for attempt in range(2):
        elapsed = time.monotonic() - _LAST_OSRM_TS
        if elapsed < 1.15:
            time.sleep(1.15 - elapsed)
        req = urllib.request.Request(url, headers={"User-Agent": HTTP_USER_AGENT})
        try:
            _LAST_OSRM_TS = time.monotonic()
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            if data.get("code") != "Ok" or not data.get("routes"):
                return None
            route_obj = data["routes"][0]
            raw_coords = route_obj["geometry"]["coordinates"]
            latlon_coords = [[round(pt[1], 5), round(pt[0], 5)] for pt in raw_coords]
            dist_km = round(float(route_obj["distance"]) / 1000.0, 1)

            snapped_wps: list[dict[str, Any]] = []
            osrm_wps = data.get("waypoints", [])
            for idx, wp in enumerate(waypoints):
                if idx < len(osrm_wps) and "location" in osrm_wps[idx]:
                    slon, slat = osrm_wps[idx]["location"]
                    snapped_wps.append(
                        {
                            "name": wp["name"],
                            "key": wp["key"],
                            "lat": round(float(slat), 5),
                            "lon": round(float(slon), 5),
                        }
                    )
                else:
                    snapped_wps.append(
                        {
                            "name": wp["name"],
                            "key": wp["key"],
                            "lat": wp["lat"],
                            "lon": wp["lon"],
                        }
                    )
            return latlon_coords, snapped_wps, dist_km
        except Exception as exc:
            logger.warning("OSRM fallback ошибка: %s", exc)
            return None
    return None


def build_verified_road_geometry(
    route_name: str,
    stops_raw: str | None,
    length_km: float | None,
    *,
    allow_network: bool = True,
) -> dict[str, Any]:
    """Строит и верифицирует реальную дорожную геометрию маршрута (с кэшем и защитой от крюков)."""
    stops_hash = compute_stops_hash(route_name, stops_raw, length_km)

    # 1. Проверяем верифицированный seed-кэш (мгновенно и работает оффлайн!)
    seed = _load_seed_cache()
    if stops_hash in seed:
        return seed[stops_hash]

    # 2. Извлекаем очищенные узлы маршрута
    waypoints = extract_route_waypoints(
        route_name,
        stops_raw,
        length_km=length_km,
        allow_network=allow_network,
    )
    fallback_coords = [[wp["lat"], wp["lon"]] for wp in waypoints]
    if not allow_network or len(waypoints) < 2:
        return {
            "stops_hash": stops_hash,
            "coordinates": fallback_coords,
            "waypoints": [
                {"name": w["name"], "key": w["key"], "lat": w["lat"], "lon": w["lon"]}
                for w in waypoints
            ],
            "routed_distance_km": None,
            "is_road_routed": False,
        }

    # 3. Запрашиваем реальную дорожную трассу через OSRM
    routed = _query_osrm_road(waypoints)

    # 4. Авто-верификация километража против Реестра: если промежуточная точка дала сильный крюк –
    # сравниваем с базовым маршрутом только по якорным терминалам и выбираем ближайший к length_km!
    anchors_only = [wp for wp in waypoints if wp.get("is_anchor")]
    if len(anchors_only) >= 2 and (
        routed is None
        or (length_km and routed[2] > length_km * 1.14 + 8.0)
    ):
        anchor_routed = _query_osrm_road(anchors_only)
        if anchor_routed is not None:
            if routed is None:
                routed = anchor_routed
            elif length_km:
                err_full = abs(routed[2] - length_km)
                err_anchor = abs(anchor_routed[2] - length_km)
                if err_anchor < err_full:
                    routed = anchor_routed

    if routed is not None:
        coords, snapped_wps, dist_km = routed
        # Обогащаем узлы промежуточными сёлами из stops_raw, лежащими строго вдоль построенной дороги (<= 5 км),
        # упорядоченными по реальному ходу трассы и «примагниченными» к дорожной линии!
        if len(coords) >= 4 and len(snapped_wps) >= 2:
            sample_step = max(1, len(coords) // 160)
            sampled = [(i, coords[i]) for i in range(0, len(coords), sample_step)]
            if sampled[-1][0] != len(coords) - 1:
                sampled.append((len(coords) - 1, coords[-1]))

            seen_wp_keys = {w["key"].split()[0] for w in snapped_wps}
            on_road_mids: list[tuple[int, dict[str, Any]]] = []
            for stop in extract_forward_stops(stops_raw)[1:-1]:
                extracted = _extract_settlement_from_stop(stop)
                if not extracted:
                    continue
                label, key = extracted
                base_key = key.split()[0]
                if base_key in seen_wp_keys or key not in KRASNOYARSK_PLACES:
                    continue
                best_match: tuple[float, int, list[float]] | None = None
                for cand in KRASNOYARSK_PLACES[key]:
                    for idx_c, pt_c in sampled:
                        d_km = _haversine_km(cand, (pt_c[0], pt_c[1]))
                        if best_match is None or d_km < best_match[0]:
                            best_match = (d_km, idx_c, pt_c)
                if best_match is not None and best_match[0] <= 5.5 and 0 < best_match[1] < len(coords) - 1:
                    seen_wp_keys.add(base_key)
                    on_road_mids.append(
                        (
                            best_match[1],
                            {
                                "name": label,
                                "key": key,
                                "lat": best_match[2][0],
                                "lon": best_match[2][1],
                            },
                        )
                    )
            if on_road_mids:
                # Сохраняем якоря + все найденные по трассе промежуточные пункты в точном порядке вдоль дороги
                anchored_with_pos: list[tuple[int, dict[str, Any]]] = []
                for w in snapped_wps:
                    idx_w = min(
                        range(len(coords)),
                        key=lambda i: (coords[i][0] - w["lat"]) ** 2 + (coords[i][1] - w["lon"]) ** 2,
                    )
                    anchored_with_pos.append((idx_w, w))
                merged = sorted(anchored_with_pos + on_road_mids, key=lambda x: x[0])
                # Убираем чересчур близкие дубликаты (< 4 км)
                deduped: list[dict[str, Any]] = []
                for _, item in merged:
                    if not deduped or _haversine_km((deduped[-1]["lat"], deduped[-1]["lon"]), (item["lat"], item["lon"])) >= 4.0:
                        deduped.append(item)
                if deduped[-1]["key"] != snapped_wps[-1]["key"]:
                    deduped.append(snapped_wps[-1])
                snapped_wps = deduped

        return {
            "stops_hash": stops_hash,
            "coordinates": coords,
            "waypoints": snapped_wps,
            "routed_distance_km": dist_km,
            "is_road_routed": True,
        }

    return {
        "stops_hash": stops_hash,
        "coordinates": fallback_coords,
        "waypoints": [
            {"name": w["name"], "key": w["key"], "lat": w["lat"], "lon": w["lon"]}
            for w in waypoints
        ],
        "routed_distance_km": None,
        "is_road_routed": False,
    }


def ensure_route_geometry(
    route: Route,
    *,
    allow_network: bool = True,
    force: bool = False,
) -> bool:
    """Обновляет кэшированную геометрию маршрута в объекте Route, только если схема остановок изменилась."""
    new_hash = compute_stops_hash(route.route_name, route.stops_raw, route.length_km)
    if (
        not force
        and route.stops_hash == new_hash
        and route.geometry_json
        and route.routed_distance_km is not None
    ):
        return False

    # Если сменился только ИП, но схема совпала со стартовым seed-кэшем – мгновенное попадание!
    geo = build_verified_road_geometry(
        route.route_name,
        route.stops_raw,
        route.length_km,
        allow_network=allow_network,
    )
    route.stops_hash = new_hash
    route.geometry_json = json.dumps(geo["coordinates"], ensure_ascii=False)
    route.waypoints_json = json.dumps(geo["waypoints"], ensure_ascii=False)
    route.routed_distance_km = geo["routed_distance_km"]
    return True


def rebuild_all_route_geometries(
    session: Session,
    *,
    allow_network: bool = True,
    force: bool = False,
) -> dict[str, int]:
    """Перестраивает реальную дорожную геометрию для всех маршрутов НР (новые/изменённые или все при force=True)."""
    routes = session.exec(
        select(Route).where(Route.is_unregulated == True)  # noqa: E712
    ).all()
    updated = 0
    routed_ok = 0
    for r in routes:
        changed = ensure_route_geometry(r, allow_network=allow_network, force=force)
        if changed:
            session.add(r)
            updated += 1
        if r.routed_distance_km is not None:
            routed_ok += 1
    if updated > 0:
        session.commit()
    return {
        "routes_total": len(routes),
        "routes_updated": updated,
        "routes_road_routed": routed_ok,
    }


def build_corridor_key(route_number_norm: str, route_name: str) -> str:
    """Объединяет маршруты-двойники (577, 577/1, 577/2) в единый коридор по базовому номеру."""
    base_num = route_number_norm.split("/")[0].strip()
    if base_num:
        return f"corridor_{base_num}"
    return f"corridor_{_norm_place(route_name)}"


def _status_priority(status: str) -> int:
    order = {
        "violation_both": 5,
        "violation_b": 4,
        "violation_v": 3,
        "borderline": 2,
        "clean": 1,
        "unassigned": 0,
        "no_data": 0,
    }
    return order.get(status, 0)


def _compute_route_status(
    route: Route,
    assessment: RouteAssessment | None,
) -> str:
    if route.carrier_id is None:
        return "unassigned"
    if assessment is None:
        return "no_data"
    if assessment.violation_b and (assessment.violation_v or assessment.violation_d):
        return "violation_both"
    if assessment.violation_b:
        return "violation_b"
    if assessment.violation_v or assessment.violation_d:
        return "violation_v"
    if assessment.is_borderline:
        return "borderline"
    return "clean"


def build_map_payload(
    session: Session,
    *,
    run_id: int | None = None,
) -> dict[str, Any]:
    """Собирает данные для интерактивной карты: реальные дорожные трассы, коридоры, перевозчики и хабы."""
    run: InspectionRun | None = session.get(InspectionRun, run_id) if run_id is not None else None
    carriers = session.exec(select(Carrier).order_by(Carrier.name)).all()
    routes = session.exec(
        select(Route)
        .where(Route.is_unregulated == True)  # noqa: E712
        .order_by(Route.route_number_norm)
    ).all()

    # Убеждаемся, что у всех маршрутов загружена геометрия (из БД или seed-кэша мгновенно)
    any_geo_saved = False
    for r in routes:
        if not r.geometry_json:
            if ensure_route_geometry(r, allow_network=False, force=False):
                session.add(r)
                any_geo_saved = True
    if any_geo_saved:
        session.commit()

    carriers_by_id = {c.id: c for c in carriers if c.id is not None}

    cases_by_carrier: dict[int, CarrierCase] = {}
    assessments_by_route_num: dict[str, tuple[CarrierCase, RouteAssessment]] = {}
    if run is not None:
        cases = session.exec(
            select(CarrierCase).where(CarrierCase.run_id == run.id)
        ).all()
        for c in cases:
            cases_by_carrier[c.carrier_id] = c
            rows = session.exec(
                select(RouteAssessment).where(RouteAssessment.carrier_case_id == c.id)
            ).all()
            for a in rows:
                assessments_by_route_num[a.route_number_snapshot] = (c, a)

    route_items: list[dict[str, Any]] = []
    corridors_map: dict[str, dict[str, Any]] = {}
    hubs_agg: dict[str, dict[str, Any]] = {}
    carrier_stats: dict[int, dict[str, Any]] = {}

    for r in routes:
        owner = carriers_by_id.get(r.carrier_id) if r.carrier_id is not None else None
        pair = assessments_by_route_num.get(r.route_number_norm)
        case_obj = pair[0] if pair else (cases_by_carrier.get(r.carrier_id) if r.carrier_id else None)
        assessment = pair[1] if pair else None

        stops_list = extract_forward_stops(r.stops_raw)
        coordinates = json.loads(r.geometry_json) if r.geometry_json else []
        waypoints = json.loads(r.waypoints_json) if r.waypoints_json else []
        status = _compute_route_status(r, assessment)
        corridor_key = build_corridor_key(r.route_number_norm, r.route_name)

        glonass_days = parse_day_list(assessment.glonass_missing_days) if assessment else []
        route_payload: dict[str, Any] = {
            "id": r.id,
            "route_number": r.route_number_norm,
            "base_number": r.route_number_norm.split("/")[0],
            "corridor_key": corridor_key,
            "route_name": r.route_name,
            "length_km": r.length_km,
            "routed_distance_km": r.routed_distance_km,
            "is_road_routed": r.routed_distance_km is not None,
            "stops": stops_list,
            "stops_count": len(stops_list),
            "roads_raw": r.roads_raw,
            "waypoints": waypoints,
            "coordinates": coordinates,
            "is_suspended": r.is_suspended,
            "permit_valid_until": r.permit_valid_until.isoformat() if r.permit_valid_until else None,
            "carrier_id": owner.id if owner else None,
            "carrier_name": owner.name if owner else None,
            "carrier_full_name": owner.full_name if owner else None,
            "carrier_inn": owner.inn if owner else None,
            "carrier_type": owner.carrier_type.value if owner else None,
            "status": status,
            "case_id": case_obj.id if case_obj else None,
            "task_number": case_obj.task_number if case_obj else None,
            "hitl_status": case_obj.hitl_status.value if case_obj else None,
            "risk_score": case_obj.risk_score if case_obj else None,
            "risk_level": case_obj.risk_level.value if (case_obj and case_obj.risk_level) else None,
            "assessment": {
                "id": assessment.id,
                "planned_m1": assessment.planned_m1,
                "planned_m2": assessment.planned_m2,
                "planned_m3": assessment.planned_m3,
                "unfulfilled_m1": assessment.unfulfilled_m1,
                "unfulfilled_m2": assessment.unfulfilled_m2,
                "unfulfilled_m3": assessment.unfulfilled_m3,
                "planned_total": assessment.planned_total,
                "unfulfilled_effective": assessment.unfulfilled_effective,
                "excused_trips_hitl": assessment.excused_trips_hitl,
                "q_fail_pct": assessment.q_fail_pct,
                "is_borderline": assessment.is_borderline,
                "violation_b": assessment.violation_b,
                "violation_v": assessment.violation_v,
                "violation_d": assessment.violation_d,
                "glonass_missing_days": assessment.glonass_missing_days,
                "glonass_missing_days_list": glonass_days,
                "glonass_missing_days_count": assessment.glonass_missing_days_count,
                "delayed_trips_gt10m": assessment.delayed_trips_gt10m,
                "match_confidence": assessment.match_confidence,
                "match_method": assessment.match_method,
            }
            if assessment
            else None,
        }
        route_items.append(route_payload)

        if owner and owner.id is not None:
            cs = carrier_stats.setdefault(
                owner.id,
                {
                    "id": owner.id,
                    "name": owner.name,
                    "full_name": owner.full_name,
                    "inn": owner.inn,
                    "carrier_type": owner.carrier_type.value,
                    "case_id": case_obj.id if case_obj else None,
                    "has_violations": case_obj.has_violations if case_obj else False,
                    "risk_score": case_obj.risk_score if case_obj else None,
                    "risk_level": case_obj.risk_level.value if (case_obj and case_obj.risk_level) else None,
                    "routes_count": 0,
                    "violations_count": 0,
                },
            )
            cs["routes_count"] += 1
            if status in ("violation_both", "violation_b", "violation_v"):
                cs["violations_count"] += 1

        cor = corridors_map.get(corridor_key)
        if cor is None:
            cor = {
                "corridor_key": corridor_key,
                "base_number": r.route_number_norm.split("/")[0],
                "route_name": r.route_name,
                "length_km": r.length_km,
                "routed_distance_km": r.routed_distance_km,
                "is_road_routed": r.routed_distance_km is not None,
                "coordinates": coordinates,
                "waypoints": waypoints,
                "stops": stops_list,
                "worst_status": status,
                "route_numbers": [],
                "routes": [],
            }
            corridors_map[corridor_key] = cor
        else:
            if len(coordinates) > len(cor["coordinates"]):
                cor["coordinates"] = coordinates
                cor["waypoints"] = waypoints
                cor["routed_distance_km"] = r.routed_distance_km
                cor["is_road_routed"] = r.routed_distance_km is not None
            if len(stops_list) > len(cor["stops"]):
                cor["stops"] = stops_list
            if _status_priority(status) > _status_priority(cor["worst_status"]):
                cor["worst_status"] = status

        cor["route_numbers"].append(r.route_number_norm)
        cor["routes"].append(route_payload)

        if waypoints:
            for wp in (waypoints[0], waypoints[-1]):
                hk = wp["key"].split()[0] if wp["key"].startswith("красноярск") else wp["key"]
                coord_list = KRASNOYARSK_PLACES.get(hk)
                lat, lon = coord_list[0] if coord_list else (wp["lat"], wp["lon"])
                hub = hubs_agg.setdefault(
                    hk,
                    {
                        "key": hk,
                        "name": "Красноярск" if hk == "красноярск" else wp["name"],
                        "lat": lat,
                        "lon": lon,
                        "routes_count": 0,
                        "violations_count": 0,
                    },
                )
                hub["routes_count"] += 1
                if status in ("violation_both", "violation_b", "violation_v"):
                    hub["violations_count"] += 1

    status_counts: dict[str, int] = defaultdict(int)
    for item in route_items:
        status_counts[item["status"]] += 1

    return {
        "run_id": run.id if run else None,
        "period_label": run.period_label if run else "Реестр маршрутов НР",
        "month_labels": json.loads(run.month_labels_json or "[]") if run else [],
        "is_quarterly": run.is_quarterly if run else False,
        "summary": {
            "routes_total": len(route_items),
            "corridors_total": len(corridors_map),
            "mapped_routes": sum(1 for r in route_items if len(r["coordinates"]) >= 2),
            "road_routed_routes": sum(1 for r in route_items if r["is_road_routed"]),
            "status_counts": dict(status_counts),
        },
        "carriers": sorted(
            carrier_stats.values(),
            key=lambda x: (-(x["risk_score"] or -1), -x["routes_count"], x["name"]),
        ),
        "corridors": sorted(corridors_map.values(), key=lambda c: c["base_number"]),
        "routes": route_items,
        "hubs": sorted(hubs_agg.values(), key=lambda h: -h["routes_count"]),
    }
