"""
hotel_matcher_ozon.py
Модуль сопоставления отелей и апартаментов между Островок (Ostrovok.ru) и Ozon Travel (ozon.ru/travel).

Основные функции:
- Поиск отелей на Ozon через браузерный движок Playwright (DuckDuckGo/Yahoo/Yandex).
- Верификация по фотографиям (перцептивный dHash, цветовой профиль).
- Верификация по координатам и карте (расстояние Гаверсинуса <= 250м).
- Верификация по точному адресу (улица, номер дома, корпус).
- Верификация по названию и брендовым токенам.
- Обработка Excel файлов: сохранение всех строк, единое строгое сопоставление по всем странам, обработка дубликатов ('Копия', #D3D3D3),
  заполнение колонок: url_ozon, hotel_name, FullAddress, comment ('Нет на Ozon').
"""

import os
import re
import sys
import time
import math
import json
import random
import socket
import sqlite3
import logging
import ipaddress
import tempfile
import subprocess
import threading
import urllib.parse
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO

import requests
from bs4 import BeautifulSoup
from PIL import Image, ImageOps
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

Image.MAX_IMAGE_PIXELS = 25_000_000


def _get_app_data_dir():
    base = os.environ.get('LOCALAPPDATA') or os.path.expanduser('~')
    path = os.path.join(base, 'HotelMatcherOzon')
    try:
        os.makedirs(path, exist_ok=True)
    except Exception:
        path = tempfile.gettempdir()
    return path


# Настройка логирования (в LOCALAPPDATA, чтобы не падать при запуске из read-only директорий)
logger = logging.getLogger("HotelMatcherOzon")
logger.setLevel(logging.INFO)
if not logger.handlers:
    formatter = logging.Formatter('%(asctime)s [%(levelname)s] %(message)s')
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(formatter)
    logger.addHandler(ch)
    try:
        log_path = os.path.join(_get_app_data_dir(), "hotel_matcher_ozon.log")
        fh = logging.FileHandler(log_path, encoding="utf-8")
        fh.setFormatter(formatter)
        logger.addHandler(fh)
    except Exception:
        pass


def _is_safe_public_url(url, allowed_host_suffixes=None):
    """Проверяет, что URL использует http/https, не ведёт на локальные/приватные IP и входит в allowlist доменов."""
    if not url or not isinstance(url, str):
        return False
    try:
        parsed = urllib.parse.urlparse(url.strip())
    except Exception:
        return False
    if parsed.scheme not in ('http', 'https'):
        return False
    host = (parsed.hostname or '').lower().rstrip('.')
    if not host or host in ('localhost', 'localhost.localdomain'):
        return False
    try:
        ip_obj = ipaddress.ip_address(host)
        if (
            ip_obj.is_private
            or ip_obj.is_loopback
            or ip_obj.is_link_local
            or ip_obj.is_multicast
            or ip_obj.is_reserved
            or ip_obj.is_unspecified
        ):
            return False
    except ValueError:
        pass
    if allowed_host_suffixes:
        if not any(host == s or host.endswith('.' + s) for s in allowed_host_suffixes):
            return False
    return True


def _sanitize_excel_text(val):
    """Нейтрализует Excel Formula Injection для строк, полученных из внешних веб-страниц."""
    if not isinstance(val, str):
        return val
    if val and val[0] in ('=', '+', '-', '@', '\t', '\r'):
        return "'" + val
    return val


class OzonBlockedError(RuntimeError):
    """Сигнализирует о серии блокировок/таймаутов со стороны Ozon или поисковика."""
    pass


class OzonCache:
    """Локальный персистентный SQLite-кэш результатов поиска и страниц отелей Ozon."""
    SEARCH_TTL_SEC = 7 * 86400
    PAGE_TTL_SEC = 30 * 86400

    def __init__(self, db_path=None):
        self.db_path = db_path or os.path.join(_get_app_data_dir(), "cache.db")
        self._lock = threading.Lock()
        self._init_db()

    def _connect(self):
        return sqlite3.connect(self.db_path, timeout=10.0)

    def _init_db(self):
        with self._lock:
            conn = self._connect()
            try:
                conn.execute(
                    "CREATE TABLE IF NOT EXISTS search_cache "
                    "(query_key TEXT PRIMARY KEY, candidates_json TEXT NOT NULL, updated_at REAL NOT NULL)"
                )
                conn.execute(
                    "CREATE TABLE IF NOT EXISTS ozon_pages "
                    "(ozon_url TEXT PRIMARY KEY, details_json TEXT NOT NULL, updated_at REAL NOT NULL)"
                )
                conn.commit()
            finally:
                conn.close()

    def get_search(self, query_key):
        now = time.time()
        with self._lock:
            conn = self._connect()
            try:
                row = conn.execute(
                    "SELECT candidates_json, updated_at FROM search_cache WHERE query_key = ?",
                    (query_key,)
                ).fetchone()
            finally:
                conn.close()
            if not row or now - row[1] > self.SEARCH_TTL_SEC:
                return None
            try:
                return json.loads(row[0])
            except Exception:
                return None

    def set_search(self, query_key, candidates):
        with self._lock:
            conn = self._connect()
            try:
                conn.execute(
                    "INSERT OR REPLACE INTO search_cache (query_key, candidates_json, updated_at) VALUES (?, ?, ?)",
                    (query_key, json.dumps(candidates, ensure_ascii=False), time.time())
                )
                conn.commit()
            finally:
                conn.close()

    def get_ozon_page(self, ozon_url):
        now = time.time()
        with self._lock:
            conn = self._connect()
            try:
                row = conn.execute(
                    "SELECT details_json, updated_at FROM ozon_pages WHERE ozon_url = ?",
                    (ozon_url,)
                ).fetchone()
            finally:
                conn.close()
            if not row or now - row[1] > self.PAGE_TTL_SEC:
                return None
            try:
                return json.loads(row[0])
            except Exception:
                return None

    def set_ozon_page(self, ozon_url, details):
        if not details or details.get('is_404'):
            return
        with self._lock:
            conn = self._connect()
            try:
                conn.execute(
                    "INSERT OR REPLACE INTO ozon_pages (ozon_url, details_json, updated_at) VALUES (?, ?, ?)",
                    (ozon_url, json.dumps(details, ensure_ascii=False), time.time())
                )
                conn.commit()
            finally:
                conn.close()


# ==============================================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ И СРАВНЕНИЕ (ИМЕНА, АДРЕСА, КООРДИНАТЫ, ФОТО)
# ==============================================================================

CYRILLIC_TO_LATIN = {
    'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'yo',
    'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'y', 'к': 'k', 'л': 'l', 'м': 'm',
    'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't', 'у': 'u',
    'ф': 'f', 'х': 'kh', 'ц': 'ts', 'ч': 'ch', 'ш': 'sh', 'щ': 'shch',
    'ъ': '', 'ы': 'y', 'ь': '', 'э': 'e', 'ю': 'yu', 'я': 'ya'
}

CITY_RU_EN = {
    'москва': 'Moscow', 'санкт-петербург': 'Saint Petersburg', 'петербург': 'Saint Petersburg',
    'питер': 'Saint Petersburg', 'владивосток': 'Vladivostok', 'екатеринбург': 'Yekaterinburg',
    'казань': 'Kazan', 'сочи': 'Sochi', 'адлер': 'Adler', 'краснодар': 'Krasnodar',
    'новосибирск': 'Novosibirsk', 'калининград': 'Kaliningrad', 'тюмень': 'Tyumen',
    'нижний новгород': 'Nizhny Novgorod', 'самара': 'Samara', 'ростов-на-дону': 'Rostov-on-Don',
    'уфа': 'Ufa', 'красноярск': 'Krasnoyarsk', 'воронеж': 'Voronezh', 'пермь': 'Perm',
    'волгоград': 'Volgograd', 'минск': 'Minsk', 'тбилиси': 'Tbilisi', 'батуми': 'Batumi',
    'ереван': 'Yerevan', 'баку': 'Baku', 'алматы': 'Almaty', 'астана': 'Astana',
    'ташкент': 'Tashkent', 'стамбул': 'Istanbul', 'анталья': 'Antalya', 'бельдиби': 'Beldibi',
    'кемер': 'Kemer', 'манавгат': 'Manavgat', 'сиде': 'Side', 'аланья': 'Alanya',
    'белек': 'Belek', 'бодрум': 'Bodrum', 'мармарис': 'Marmaris', 'дубай': 'Dubai',
    'абу-даби': 'Abu Dhabi', 'шарджа': 'Sharjah', 'пхукет': 'Phuket', 'паттaйя': 'Pattaya',
    'паттайя': 'Pattaya', 'бангкок': 'Bangkok', 'париж': 'Paris', 'лондон': 'London',
    'рим': 'Rome', 'милан': 'Milan', 'барселона': 'Barcelona', 'мадрид': 'Madrid',
    'прага': 'Prague', 'вена': 'Vienna', 'будапешт': 'Budapest', 'берлин': 'Berlin',
    'токио': 'Tokyo', 'сеул': 'Seoul', 'шанхай': 'Shanghai', 'пекин': 'Beijing',
    'хургада': 'Hurghada', 'шарм-эль-шейх': 'Sharm El Sheikh', 'каир': 'Cairo'
}
CITY_EN_RU = {v.lower(): k.title() for k, v in CITY_RU_EN.items()}
CITY_EN_RU.update({
    'st petersburg': 'Санкт-Петербург', 'st. petersburg': 'Санкт-Петербург',
    'saint-petersburg': 'Санкт-Петербург', 'ekaterinburg': 'Екатеринбург',
    'rostov on don': 'Ростов-на-Дону', 'sharm el-sheikh': 'Шарм-эль-Шейх'
})

EN_TO_RU_WORDS = {
    'hotel': 'отель', 'resort': 'курорт', 'apartments': 'апартаменты', 'apartment': 'апартаменты',
    'apart': 'апарт', 'boutique': 'бутик', 'palace': 'палас', 'grand': 'гранд',
    'park': 'парк', 'plaza': 'плаза', 'suites': 'сьютс', 'suite': 'сьют',
    'business': 'бизнес', 'people': 'пипл', 'city': 'сити', 'center': 'центр',
    'centre': 'центр', 'central': 'центральный', 'inn': 'инн', 'hostel': 'хостел',
    'villa': 'вилла', 'guest': 'гостевой', 'house': 'дом', 'club': 'клуб',
    'spa': 'спа', 'beach': 'бич', 'garden': 'гарден', 'royal': 'роял',
    'golden': 'золотой', 'triangle': 'треугольник', 'east': 'восток',
    'street': 'улица', 'st': 'улица', 'ave': 'проспект', 'avenue': 'проспект',
    'prospekt': 'проспект', 'prospect': 'проспект', 'lane': 'переулок', 'per': 'переулок',
    'ulitsa': 'улица', 'ul': 'улица', 'bulvar': 'бульвар', 'boulevard': 'бульвар'
}
RU_TO_EN_WORDS = {
    'отель': 'hotel', 'гостиница': 'hotel', 'курорт': 'resort', 'апартаменты': 'apartments',
    'апарт-отель': 'apart hotel', 'бутик': 'boutique', 'палас': 'palace', 'гранд': 'grand',
    'парк': 'park', 'плаза': 'plaza', 'бизнес': 'business', 'сити': 'city',
    'центр': 'center', 'центральный': 'central', 'хостел': 'hostel', 'вилла': 'villa',
    'гостевой': 'guest', 'дом': 'house', 'клуб': 'club', 'спа': 'spa',
    'улица': 'street', 'ул': 'street', 'проспект': 'prospekt', 'пр': 'prospekt',
    'переулок': 'lane', 'пер': 'lane', 'бульвар': 'boulevard', 'набережная': 'embankment'
}

def transliterate(text):
    if not text:
        return ""
    res = []
    for char in text.lower():
        res.append(CYRILLIC_TO_LATIN.get(char, char))
    return "".join(res)

def latin_to_cyrillic(text):
    if not text:
        return ""
    s = text.lower()
    digraphs = [
        ('shch', 'щ'), ('sch', 'щ'), ('zh', 'ж'), ('kh', 'х'), ('ts', 'ц'),
        ('ch', 'ч'), ('sh', 'ш'), ('yu', 'ю'), ('ju', 'ю'), ('ya', 'я'),
        ('ja', 'я'), ('yo', 'ё'), ('ye', 'е'), ('je', 'е'), ('oo', 'у'),
        ('ee', 'и'), ('ea', 'и'), ('ck', 'к'), ('ph', 'ф'), ('th', 'т'),
        ('qu', 'кв'), ('ey', 'ей'), ('ay', 'ай'), ('oy', 'ой')
    ]
    for lat, cyr in digraphs:
        s = s.replace(lat, cyr)
    singles = {
        'a': 'а', 'b': 'б', 'c': 'к', 'd': 'д', 'e': 'е', 'f': 'ф', 'g': 'г',
        'h': 'х', 'i': 'и', 'j': 'дж', 'k': 'к', 'l': 'л', 'm': 'м', 'n': 'н',
        'o': 'о', 'p': 'п', 'q': 'к', 'r': 'р', 's': 'с', 't': 'т', 'u': 'у',
        'v': 'в', 'w': 'в', 'x': 'кс', 'y': 'и', 'z': 'з'
    }
    return "".join(singles.get(ch, ch) for ch in s)

def has_cyrillic(text):
    return bool(re.search(r'[а-яёА-ЯЁ]', text or ''))

def has_latin(text):
    return bool(re.search(r'[a-zA-Z]', text or ''))

def to_russian_variant(text):
    if not text:
        return ""
    words = re.split(r'(\W+)', text)
    out = []
    for w in words:
        wl = w.lower()
        if wl in CITY_EN_RU:
            out.append(CITY_EN_RU[wl])
        elif wl in EN_TO_RU_WORDS:
            out.append(EN_TO_RU_WORDS[wl])
        elif has_latin(w) and not has_cyrillic(w):
            out.append(latin_to_cyrillic(w))
        else:
            out.append(w)
    return "".join(out).strip()

def to_english_variant(text):
    if not text:
        return ""
    words = re.split(r'(\W+)', text)
    out = []
    for w in words:
        wl = w.lower()
        if wl in CITY_RU_EN:
            out.append(CITY_RU_EN[wl])
        elif wl in RU_TO_EN_WORDS:
            out.append(RU_TO_EN_WORDS[wl])
        elif has_cyrillic(w):
            out.append(transliterate(w))
        else:
            out.append(w)
    return "".join(out).strip()

def translate_city_ru(city):
    if not city:
        return ""
    c_low = city.strip().lower()
    if c_low in CITY_EN_RU:
        return CITY_EN_RU[c_low]
    if has_latin(city) and not has_cyrillic(city):
        return latin_to_cyrillic(city).title()
    return city

def translate_city_en(city):
    if not city:
        return ""
    c_low = city.strip().lower()
    if c_low in CITY_RU_EN:
        return CITY_RU_EN[c_low]
    if has_cyrillic(city):
        return transliterate(city).title()
    return city

def normalize_text(text):
    if not text:
        return ""
    text = str(text).lower()
    text = re.sub(r'[,.\'"«»()\[\]{};:!?_\\/`~@#$%^&*+=|]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def clean_accommodation_name(name):
    if not name:
        return ""
    n = name.lower()
    # Удаление категорий звезд
    n = re.sub(r'\b\d+\s*\*\b', ' ', n)
    n = re.sub(r'\b\d+\s*звезд\w*\b', ' ', n)
    n = re.sub(r'\b\d+\s*stars?\b', ' ', n)
    # Удаление типов объектов (включая составные с дефисом)
    keywords = [
        'меблированные комнаты', 'гостевой дом', 'база отдыха', 'апарт-отель', 'апарт отель',
        'мини-отель', 'мини отель', 'бутик-отель', 'бутик отель', 'парк-отель', 'парк отель',
        'эко-отель', 'эко отель', 'квартира-студия', 'guest house', 'furnished rooms',
        'mini-hotel', 'mini hotel', 'boutique hotel', 'apart-hotel', 'apart hotel',
        'отель', 'гостиница', 'апартаменты', 'апартамент', 'апарты', 'квартира',
        'хостел', 'турбаза', 'вилла', 'резиденция', 'усадьба', 'глэмпинг', 'кемпинг',
        'санаторий', 'пансионат', 'студия', 'однокомнатная', 'однокомнатные',
        'двухкомнатная', 'двухкомнатные', 'трехкомнатная', 'трехкомнатные',
        '1-комнатная', '2-комнатная', '3-комнатная', '1к', '2к', '3к',
        'hotel', 'resort', 'apartments', 'apartment', 'apart', 'suites', 'suite',
        'inn', 'hostel', 'guesthouse', 'boutique', 'spa', 'villa', 'lodge', 'studio'
    ]
    for kw in sorted(keywords, key=len, reverse=True):
        n = re.sub(r'(?:^|\s)' + re.escape(kw) + r'(?=$|\s|[,.\-])', ' ', n)
    return normalize_text(n)

def fuzzy_word_match(w1, w2):
    if not w1 or not w2:
        return False
    if w1 == w2:
        return True
    t1 = transliterate(w1)
    t2 = transliterate(w2)
    if t1 == t2:
        return True
    if len(t1) >= 4 and len(t2) >= 4:
        if t1 in t2 or t2 in t1:
            return True
        if abs(len(t1) - len(t2)) <= 1:
            diffs = sum(c1 != c2 for c1, c2 in zip(t1, t2)) + abs(len(t1) - len(t2))
            if diffs <= 1:
                return True
    return False

def compare_names(name1, name2):
    c1 = clean_accommodation_name(name1)
    c2 = clean_accommodation_name(name2)
    if not c1 or not c2:
        return 0.0
    if c1 == c2:
        return 1.0

    words1 = [w for w in c1.split() if len(w) > 1]
    words2 = [w for w in c2.split() if len(w) > 1]
    if not words1 or not words2:
        return 0.0

    matched = 0
    used2 = set()
    for w1 in words1:
        for idx2, w2 in enumerate(words2):
            if idx2 not in used2 and fuzzy_word_match(w1, w2):
                matched += 1
                used2.add(idx2)
                break

    score = 2.0 * matched / (len(words1) + len(words2))
    return min(1.0, score)

def normalize_house(h):
    if not h:
        return ""
    h = str(h).strip().lower()
    h = re.sub(r'^(д|дом|№|no|строение|стр|building|bld)\.?\s*', '', h)
    h = re.sub(r'\s+', '', h)
    return h

def compare_houses(h1, h2):
    n1 = normalize_house(h1)
    n2 = normalize_house(h2)
    if not n1 or not n2:
        return 0.5
    if n1 == n2:
        return 1.0
    num1 = re.search(r'\d+', n1)
    num2 = re.search(r'\d+', n2)
    if num1 and num2:
        return 1.0 if num1.group(0) == num2.group(0) else 0.0
    return 0.0

def extract_house_numbers(addr):
    if not addr:
        return []
    nums = re.findall(r'(?:д\.?|дом|№|no\.?)\s*(\d+)', str(addr), re.I)
    if not nums:
        nums = [n for n in re.findall(r'(?:^|[\s,])(\d+)(?=[a-zа-я/]|[\s,]|$)', str(addr), re.I) if len(n) <= 4]
    return nums

def compare_addresses(addr1, addr2):
    if not addr1 or not addr2:
        return 0.0
    a1 = normalize_text(addr1)
    a2 = normalize_text(addr2)
    if a1 == a2:
        return 1.0

    houses1 = re.findall(r'(?:д\.?|дом|№|no\.?)\s*(\d+[a-zа-я]?(?:/\d+)?)', addr1, re.I)
    houses2 = re.findall(r'(?:д\.?|дом|№|no\.?)\s*(\d+[a-zа-я]?(?:/\d+)?)', addr2, re.I)
    if not houses1:
        houses1 = re.findall(r'(?:^|[\s,])(\d+[a-zа-я]?(?:/\d+)?)(?=[\s,]|$)', addr1, re.I)
    if not houses2:
        houses2 = re.findall(r'(?:^|[\s,])(\d+[a-zа-я]?(?:/\d+)?)(?=[\s,]|$)', addr2, re.I)
    house_score = 0.5
    if houses1 and houses2:
        house_score = max(compare_houses(h1, h2) for h1 in houses1 for h2 in houses2)

    words1 = [w for w in a1.split() if len(w) > 2]
    words2 = [w for w in a2.split() if len(w) > 2]
    if not words1 or not words2:
        return house_score

    matched = 0
    for w1 in words1:
        if any(fuzzy_word_match(w1, w2) for w2 in words2):
            matched += 1

    overlap = matched / max(len(words1), 1)
    if house_score == 0.0 and overlap < 0.8:
        return 0.2
    return min(1.0, 0.4 * house_score + 0.6 * overlap)

def haversine_distance_meters(lat1, lon1, lat2, lon2):
    try:
        lat1, lon1 = float(lat1), float(lon1)
        lat2, lon2 = float(lat2), float(lon2)
    except (ValueError, TypeError):
        return None
    r = 6371000.0
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)
    delta_phi = math.radians(lat2 - lat1)
    delta_lambda = math.radians(lon2 - lon1)
    a = math.sin(delta_phi / 2.0)**2 + math.cos(phi1) * math.cos(phi2) * math.sin(delta_lambda / 2.0)**2
    a = min(1.0, max(0.0, a))
    c = 2.0 * math.atan2(math.sqrt(a), math.sqrt(1.0 - a))
    return r * c


# ==============================================================================
# ПЕРЦЕПТИВНОЕ СРАВНЕНИЕ ФОТОГРАФИЙ (dHash + Цвет)
# ==============================================================================

def compute_dhash(img, hash_size=8):
    try:
        img_gray = img.convert('L').resize((hash_size + 1, hash_size), Image.Resampling.LANCZOS)
        pixels = list(img_gray.getdata())
        diff = []
        for row in range(hash_size):
            row_start = row * (hash_size + 1)
            for col in range(hash_size):
                diff.append(pixels[row_start + col] > pixels[row_start + col + 1])
        decimal_val = 0
        for index, val in enumerate(diff):
            if val:
                decimal_val += 1 << index
        return decimal_val
    except Exception:
        return None

def compute_ahash(img, hash_size=8):
    try:
        img_gray = img.convert('L').resize((hash_size, hash_size), Image.Resampling.LANCZOS)
        pixels = list(img_gray.getdata())
        avg = sum(pixels) / len(pixels)
        val = 0
        for i, p in enumerate(pixels):
            if p >= avg:
                val += 1 << i
        return val
    except Exception:
        return None

def hamming_dist(h1, h2):
    return bin(h1 ^ h2).count('1')

def _crop_variants(img):
    """Возвращает словарь вариантов кадрирования для устойчивости к обрезкам и ракурсам."""
    variants = {'full': img}
    w, h = img.size
    if w >= 50 and h >= 50:
        variants['crop80'] = img.crop((int(w * 0.1), int(h * 0.1), int(w * 0.9), int(h * 0.9)))
    if w >= 60 and h >= 60:
        variants['crop70'] = img.crop((int(w * 0.15), int(h * 0.15), int(w * 0.85), int(h * 0.85)))
    if w >= 60 and h >= 60:
        s = min(w, h)
        l = (w - s) // 2
        t = (h - s) // 2
        sq_c = ImageOps.autocontrast(img.crop((l, t, l + s, t + s)))
        variants['sq_center'] = sq_c
        if w > h * 1.15:
            variants['sq_a'] = ImageOps.autocontrast(img.crop((0, 0, s, s)))
            variants['sq_b'] = ImageOps.autocontrast(img.crop((w - s, 0, w, s)))
        elif h > w * 1.15:
            variants['sq_a'] = ImageOps.autocontrast(img.crop((0, 0, s, s)))
            variants['sq_b'] = ImageOps.autocontrast(img.crop((0, h - s, s, h)))
    return variants

def _compute_rgb_hist(img, bins=4):
    """64-биновая (4x4x4) нормализованная цветовая гистограмма — инвариантна к обрезке и ракурсу."""
    try:
        small = img.resize((48, 48), Image.Resampling.BILINEAR)
        step = 256 // bins
        hist = [0.0] * (bins * bins * bins)
        pixels = list(small.getdata())
        total = len(pixels) or 1
        for r, g, b in pixels:
            idx = (r // step) * (bins * bins) + (g // step) * bins + (b // step)
            hist[idx] += 1.0
        return [v / total for v in hist]
    except Exception:
        return None

def compute_photo_features(img_bytes):
    try:
        img = ImageOps.exif_transpose(Image.open(BytesIO(img_bytes))).convert('RGB')
        dhash = compute_dhash(img)
        ahash = compute_ahash(img)
        if dhash is None:
            return None

        variants = _crop_variants(img)
        dhashes = {}
        for k, v_img in variants.items():
            dh = compute_dhash(v_img)
            if dh is not None:
                dhashes[k] = dh

        ahash_sq = compute_ahash(variants['sq_center']) if 'sq_center' in variants else ahash
        dhash_flip = compute_dhash(img.transpose(Image.FLIP_LEFT_RIGHT))
        dhash_sq_flip = compute_dhash(variants['sq_center'].transpose(Image.FLIP_LEFT_RIGHT)) if 'sq_center' in variants else dhash_flip

        img_small = img.resize((3, 3), Image.Resampling.LANCZOS)
        colors = list(img_small.getdata())
        hist = _compute_rgb_hist(img)
        return {
            'dhash': dhash,
            'dhashes': dhashes,
            'dhash_crop': dhashes.get('crop80'),
            'dhash_crop70': dhashes.get('crop70'),
            'dhash_flip': dhash_flip,
            'dhash_sq_flip': dhash_sq_flip,
            'ahash': ahash,
            'ahash_sq': ahash_sq,
            'colors': colors,
            'hist': hist,
        }
    except Exception:
        return None

def _hamming_to_sim(dist):
    if dist <= 12:
        return max(0.0, 1.0 - (dist / 32.0))
    return max(0.0, 0.625 - ((dist - 12) / 14.0))

def compare_photos(feat1, feat2):
    if not feat1 or not feat2 or feat1.get('dhash') is None or feat2.get('dhash') is None:
        return 0.0

    # Перекрестное сравнение всех кропов (full <-> crop80/crop70/sq_center/sq_a/sq_b)
    dh1_map = feat1.get('dhashes') or {'full': feat1['dhash']}
    dh2_map = feat2.get('dhashes') or {'full': feat2['dhash']}
    best_direct = 0.0
    for k1, h1 in dh1_map.items():
        if h1 is None:
            continue
        for k2, h2 in dh2_map.items():
            if h2 is None:
                continue
            s = _hamming_to_sim(hamming_dist(h1, h2))
            if k1 != 'full' or k2 != 'full':
                s *= 0.97
            if s > best_direct:
                best_direct = s

    # Зеркальное сравнение (смена ракурса/отражение)
    flip_sim = 0.0
    for fk in ('dhash_flip', 'dhash_sq_flip'):
        fh2 = feat2.get(fk)
        if fh2 is not None:
            for h1 in (feat1.get('dhash'), dh1_map.get('sq_center')):
                if h1 is not None:
                    s = _hamming_to_sim(hamming_dist(h1, fh2)) * 0.94
                    if s > flip_sim:
                        flip_sim = s

    ahash_sim = 0.0
    for a1 in (feat1.get('ahash'), feat1.get('ahash_sq')):
        if a1 is None:
            continue
        for a2 in (feat2.get('ahash'), feat2.get('ahash_sq')):
            if a2 is None:
                continue
            s = _hamming_to_sim(hamming_dist(a1, a2))
            if s > ahash_sim:
                ahash_sim = s

    struct_sim = max(best_direct, flip_sim)
    if ahash_sim > 0 and flip_sim < struct_sim:
        struct_sim = 0.78 * struct_sim + 0.22 * ahash_sim

    c1 = feat1['colors']
    c2 = feat2['colors']
    c_diff_direct = sum(abs(p1[0]-p2[0]) + abs(p1[1]-p2[1]) + abs(p1[2]-p2[2]) for p1, p2 in zip(c1, c2)) / (len(c1) * 3 * 255.0)
    c2_flip = [c2[2], c2[1], c2[0], c2[5], c2[4], c2[3], c2[8], c2[7], c2[6]] if len(c2) == 9 else c2
    c_diff_flip = sum(abs(p1[0]-p2[0]) + abs(p1[1]-p2[1]) + abs(p1[2]-p2[2]) for p1, p2 in zip(c1, c2_flip)) / (len(c1) * 3 * 255.0)
    grid_color_sim = max(0.0, 1.0 - min(c_diff_direct, c_diff_flip))

    hist_sim = 0.0
    h1_hist = feat1.get('hist')
    h2_hist = feat2.get('hist')
    if h1_hist and h2_hist and len(h1_hist) == len(h2_hist):
        hist_sim = sum(min(a, b) for a, b in zip(h1_hist, h2_hist))

    color_sim = max(grid_color_sim, hist_sim * 0.96)
    return 0.72 * struct_sim + 0.28 * color_sim

def compare_photo_sets(imgs1_features, imgs2_features):
    if not imgs1_features or not imgs2_features:
        return 0.0
    max_sim = 0.0
    strong_hits = 0
    for f1 in imgs1_features:
        best_for_f1 = 0.0
        for f2 in imgs2_features:
            s = compare_photos(f1, f2)
            if s > best_for_f1:
                best_for_f1 = s
            if s > max_sim:
                max_sim = s
        if best_for_f1 >= 0.70:
            strong_hits += 1
    # Если совпало 2 и более разных фото из галереи — дополнительная уверенность
    if strong_hits >= 2:
        max_sim = min(1.0, max_sim + 0.06)
    return max_sim


# ==============================================================================
# ИЗВЛЕЧЕНИЕ ДАННЫХ ИЗ OSTROVOK
# ==============================================================================

class OstrovokExtractor:
    _cache = {}
    _lock = threading.Lock()

    def __init__(self, timeout=12):
        self.timeout = timeout
        self._thread_local = threading.local()
        self._sessions = []
        self._sessions_lock = threading.Lock()

    def _get_session(self):
        sess = getattr(self._thread_local, 'session', None)
        if sess is None:
            sess = requests.Session()
            sess.headers.update({
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
                'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
                'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8'
            })
            self._thread_local.session = sess
            with self._sessions_lock:
                self._sessions.append(sess)
        return sess

    def close(self):
        with self._sessions_lock:
            for sess in self._sessions:
                try:
                    sess.close()
                except Exception:
                    pass
            self._sessions.clear()

    def _safe_get(self, url):
        curr = url
        sess = self._get_session()
        for _ in range(5):
            if not _is_safe_public_url(curr, allowed_host_suffixes=('ostrovok.ru',)):
                return None
            resp = sess.get(curr, timeout=self.timeout, allow_redirects=False)
            if resp.status_code in (301, 302, 303, 307, 308):
                loc = resp.headers.get('Location')
                if not loc:
                    return resp
                curr = urllib.parse.urljoin(curr, loc)
                continue
            return resp
        return None

    def fetch_hotel_data(self, url=None, mid=None):
        extracted_mid = None
        if mid and str(mid).strip().isdigit():
            extracted_mid = str(mid).strip()
        elif url:
            m_mid = re.search(r'mid(?:[=_])?(\d+)', str(url), re.I)
            if m_mid:
                extracted_mid = m_mid.group(1)

        if extracted_mid:
            with OstrovokExtractor._lock:
                if extracted_mid in OstrovokExtractor._cache:
                    return OstrovokExtractor._cache[extracted_mid]

        urls_to_try = []
        if url and _is_safe_public_url(str(url), allowed_host_suffixes=('ostrovok.ru',)):
            u_clean = str(url).strip()
            urls_to_try.append(u_clean)
        if extracted_mid:
            u1 = f"https://ostrovok.ru/hotel/_/_/mid{extracted_mid}"
            u2 = f"https://ostrovok.ru/hotel/russia/city/mid{extracted_mid}"
            if u1 not in urls_to_try:
                urls_to_try.append(u1)
            if u2 not in urls_to_try:
                urls_to_try.append(u2)

        for target_url in urls_to_try:
            for attempt in range(2):
                try:
                    resp = self._safe_get(target_url)
                    if resp is None:
                        break
                    if resp.status_code == 200:
                        parsed = self._parse_html(resp.text, resp.url, extracted_mid)
                        if parsed and parsed.get('name'):
                            if extracted_mid:
                                with OstrovokExtractor._lock:
                                    OstrovokExtractor._cache[extracted_mid] = parsed
                            return parsed
                        break
                    if resp.status_code == 404:
                        break
                    if resp.status_code in (403, 429):
                        time.sleep(1.5 * (attempt + 1))
                except Exception as e:
                    logger.debug(f"Ostrovok fetch err {target_url}: {e}")
                    time.sleep(0.5)

        return None

    def _iter_jsonld_items(self, raw_data):
        if isinstance(raw_data, dict):
            if '@graph' in raw_data and isinstance(raw_data['@graph'], list):
                for item in raw_data['@graph']:
                    if isinstance(item, dict):
                        yield item
            else:
                yield raw_data
        elif isinstance(raw_data, list):
            for item in raw_data:
                if isinstance(item, dict):
                    yield item

    def _parse_html(self, html, final_url, default_mid=None):
        soup = BeautifulSoup(html, 'html.parser')
        name = ""
        address = ""
        city = ""
        country = ""
        images = []
        lat = None
        lon = None
        mid = default_mid

        for script in soup.find_all('script', type='application/ld+json'):
            try:
                raw_json = json.loads(script.string or '')
                for data in self._iter_jsonld_items(raw_json):
                    if data.get('@type') in ('Hotel', 'LodgingBusiness', 'Resort', 'Hostel', 'BedAndBreakfast'):
                        name = name or data.get('name', '')
                        img = data.get('image', [])
                        if isinstance(img, list):
                            images.extend([im for im in img if isinstance(im, str)])
                        elif isinstance(img, str):
                            images.append(img)
                        addr_info = data.get('address', {})
                        if isinstance(addr_info, dict):
                            address = address or addr_info.get('streetAddress', '')
                            city = city or addr_info.get('addressLocality', '')
                            country = country or addr_info.get('addressCountry', '')
                        geo = data.get('geo', {})
                        if isinstance(geo, dict):
                            lat = lat if lat is not None else geo.get('latitude')
                            lon = lon if lon is not None else geo.get('longitude')
            except Exception:
                pass

        if not name:
            h1 = soup.find('h1')
            if h1:
                name = h1.get_text(strip=True)

        if not address:
            addr_elem = soup.find(class_=re.compile(r'address|location', re.I))
            if addr_elem:
                address = addr_elem.get_text(strip=True)

        for img_tag in soup.find_all('img', src=True):
            src = img_tag['src']
            if ('cdn.ostrovok.ru' in src or 'hotel' in src) and not src.endswith('.svg'):
                if src.startswith('//'):
                    src = 'https:' + src
                if src not in images and len(images) < 8:
                    images.append(src)

        return {
            'name': name.strip(),
            'address': address.strip(),
            'city': city.strip(),
            'country': country.strip(),
            'latitude': lat,
            'longitude': lon,
            'images': images[:8],
            'canonical_url': final_url,
            'mid': mid
        }


# ==============================================================================
# БРАУЗЕРНЫЙ ПОИСК И ЭКСТРАКТОР КАНДИДАТОВ OZON (PLAYWRIGHT)
# ==============================================================================

class BrowserOzonSearcher:
    """
    Браузерный поисковый и аналитический движок Ozon Travel на базе Playwright / Chromium.
    Использует DuckDuckGo и Yahoo в браузере для обнаружения прямых ссылок Ozon,
    затем извлекает DOM/JSON-LD (название, полный адрес, координаты и фотографии).
    """
    _search_lock = threading.Lock()
    _last_search_time = 0.0

    def __init__(self, chrome_path=None, cache=None):
        self.chrome_path = chrome_path or r"C:\Program Files\Google\Chrome\Application\chrome.exe"
        if not os.path.exists(self.chrome_path):
            edge_path = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
            if os.path.exists(edge_path):
                self.chrome_path = edge_path

        self.cache = cache or OzonCache()
        self.playwright = None
        self.browser = None
        self.context = None
        self.page = None
        self._cdp = None
        self._win_id = None
        self._chrome_proc = None
        self.is_active = False
        self._domain_last_req = {}
        self._ozon_consecutive_blocks = 0
        self._search_consecutive_blocks = 0

    def _pace(self, domain, min_delay, max_delay, streak=0):
        backoff = min(15.0, (2.0 ** streak) - 1.0) if streak > 0 else 0.0
        wait_gap = random.uniform(min_delay, max_delay) + backoff
        now = time.time()
        last = self._domain_last_req.get(domain, 0.0)
        if now - last < wait_gap:
            time.sleep(wait_gap - (now - last))
        self._domain_last_req[domain] = time.time()

    def _ensure_alive(self):
        if self.is_active and self.page:
            try:
                if not self.page.is_closed():
                    return True
            except Exception:
                pass
            self.close()
        return self.start()

    def _show_window(self):
        try:
            if self._cdp and self._win_id:
                self._cdp.send('Browser.setWindowBounds', {
                    'windowId': self._win_id,
                    'bounds': {'left': 120, 'top': 80, 'width': 1080, 'height': 820, 'windowState': 'normal'}
                })
            if self.page:
                self.page.bring_to_front()
        except Exception:
            pass

    def _hide_window(self):
        try:
            if self._cdp and self._win_id:
                self._cdp.send('Browser.setWindowBounds', {
                    'windowId': self._win_id,
                    'bounds': {'left': -32000, 'top': -32000, 'width': 1024, 'height': 768, 'windowState': 'normal'}
                })
        except Exception:
            pass

    def _find_free_port(self):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.bind(('127.0.0.1', 0))
            return s.getsockname()[1]

    def start(self):
        with BrowserOzonSearcher._search_lock:
            if self.is_active and self.context and self.page:
                return True
            try:
                from playwright.sync_api import sync_playwright
                self.playwright = sync_playwright().start()

                profile_dir = os.path.join(
                    os.environ.get('LOCALAPPDATA', os.path.expanduser('~')),
                    'HotelMatcherOzon', 'browser_profile'
                )
                os.makedirs(profile_dir, exist_ok=True)
                for lock_name in ('SingletonLock', 'SingletonSocket', 'SingletonCookie'):
                    lp = os.path.join(profile_dir, lock_name)
                    if os.path.exists(lp):
                        try:
                            os.remove(lp)
                        except Exception:
                            pass

                for attempt_prof in range(2):
                    cur_prof = profile_dir if attempt_prof == 0 else f"{profile_dir}_{os.getpid()}"
                    os.makedirs(cur_prof, exist_ok=True)
                    port = self._find_free_port()
                    cmd = [
                        self.chrome_path,
                        f'--remote-debugging-port={port}',
                        f'--user-data-dir={cur_prof}',
                        '--window-position=-32000,-32000',
                        '--window-size=1280,800',
                        '--no-first-run',
                        '--no-default-browser-check',
                    ]
                    self._chrome_proc = subprocess.Popen(
                        cmd,
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL
                    )

                    # Ждем готовности CDP порта в обход системного прокси
                    connected = False
                    os.environ['NO_PROXY'] = '127.0.0.1,localhost'
                    os.environ['no_proxy'] = '127.0.0.1,localhost'
                    for _ in range(25):
                        if self._chrome_proc.poll() is not None:
                            break
                        try:
                            r_ver = requests.get(
                                f'http://127.0.0.1:{port}/json/version',
                                timeout=1.0,
                                proxies={'http': None, 'https': None}
                            )
                            ws_url = r_ver.json().get('webSocketDebuggerUrl') if r_ver.status_code == 200 else None
                            if ws_url:
                                self.browser = self.playwright.chromium.connect_over_cdp(ws_url)
                                connected = True
                                break
                        except Exception:
                            pass
                        time.sleep(0.25)

                    if connected:
                        break
                    try:
                        if self._chrome_proc:
                            self._chrome_proc.terminate()
                    except Exception:
                        pass

                if not connected:
                    raise RuntimeError("Не удалось подключиться к Chrome по CDP")

                self.context = self.browser.contexts[0] if self.browser.contexts else self.browser.new_context()
                self.page = self.context.pages[0] if self.context.pages else self.context.new_page()

                try:
                    self._cdp = self.context.new_cdp_session(self.page)
                    win = self._cdp.send('Browser.getWindowForTarget')
                    self._win_id = win.get('windowId')
                except Exception:
                    self._cdp = None
                    self._win_id = None

                self.is_active = True
                logger.info("Браузерный поисковый движок Ozon успешно запущен (нативный Chrome + сохранение cookies).")
                return True
            except Exception as e:
                logger.error(f"Ошибка запуска браузера Chrome: {e}")
                self.close()
                return False

    def close(self):
        try:
            if self.browser:
                self.browser.close()
        except Exception:
            pass
        try:
            if self.playwright:
                self.playwright.stop()
        except Exception:
            pass
        try:
            if self._chrome_proc and self._chrome_proc.poll() is None:
                self._chrome_proc.terminate()
                self._chrome_proc.wait(timeout=3)
        except Exception:
            try:
                if self._chrome_proc:
                    self._chrome_proc.kill()
            except Exception:
                pass
        self.page = None
        self.context = None
        self.browser = None
        self._cdp = None
        self._win_id = None
        self._chrome_proc = None
        self.playwright = None
        self.is_active = False

    def _clean_ozon_url(self, raw_url):
        if not raw_url:
            return None
        try:
            parsed_raw = urllib.parse.urlparse(raw_url.strip())
        except Exception:
            return None
        host_raw = (parsed_raw.hostname or '').lower()

        # Раскрываем редиректы Yahoo/DDG по строгому hostname
        if (host_raw == 'r.search.yahoo.com' or host_raw.endswith('.search.yahoo.com')) and '/RU=' in raw_url:
            m_ru = re.search(r'/RU=([^/]+)/', raw_url)
            if m_ru:
                raw_url = urllib.parse.unquote(m_ru.group(1))
        elif (host_raw == 'duckduckgo.com' or host_raw.endswith('.duckduckgo.com')) and parsed_raw.path.startswith('/l/') and 'uddg=' in raw_url:
            m_ud = re.search(r'uddg=([^&]+)', raw_url)
            if m_ud:
                raw_url = urllib.parse.unquote(m_ud.group(1))

        if not _is_safe_public_url(raw_url, allowed_host_suffixes=('ozon.ru',)):
            return None

        parsed = urllib.parse.urlparse(raw_url)
        if not parsed.path.startswith('/travel/hotels/product/'):
            return None

        qs = urllib.parse.parse_qs(parsed.query)
        base = f"https://www.ozon.ru{parsed.path}".rstrip('/')
        base = re.sub(r'/(reviews|photos|about|prices)$', '', base) + '/'

        city_id = re.sub(r'\D', '', str(qs.get('cityOrRegionId', [''])[0]))
        hotel_id = re.sub(r'\D', '', str(qs.get('hotelId', [''])[0]))
        if city_id and hotel_id:
            return f"{base}?Dlts=2&cityOrRegionId={city_id}&hotelId={hotel_id}"
        return base

    def _build_full_ozon_url(self, base_url, city_id=None, hotel_id=None):
        base = base_url.split('?')[0].split('#')[0].strip().rstrip('/')
        base = re.sub(r'/(reviews|photos|about|prices)$', '', base) + '/'
        c_id = re.sub(r'\D', '', str(city_id)) if city_id else ''
        h_id = re.sub(r'\D', '', str(hotel_id)) if hotel_id else ''
        if c_id and h_id:
            return f"{base}?Dlts=2&cityOrRegionId={c_id}&hotelId={h_id}"
        elif h_id:
            return f"{base}?Dlts=2&hotelId={h_id}"
        elif c_id:
            return f"{base}?Dlts=2&cityOrRegionId={c_id}"
        return base

    def _parse_candidate_text(self, title, text):
        name = ""
        loc = ""
        clean_title = re.sub(r'[\U00010000-\U0010ffff]', '', title or '').strip()
        clean_title = re.sub(r'\s*[-|–—]\s*OZON.*$', '', clean_title, flags=re.I).strip()
        clean_title = re.sub(r'^[\s\-–—]+OZON\s*', '', clean_title, flags=re.I).strip()

        m_t = re.search(r'^(.*?)\s*,\s*\(([^)]+)\)', clean_title)
        if m_t:
            name = m_t.group(1).strip()
            loc = m_t.group(2).strip()

        if not name:
            # Убираем скобки в конце вида (Москва, Россия)
            m_p = re.search(r'^(.*?)\s*\(([^)]+)\)\s*$', clean_title)
            if m_p:
                name = m_p.group(1).strip()
                loc = m_p.group(2).strip()

        if not name:
            name = re.sub(r'(\s*,\s*цены на.*|\s*,\s*отзывы.*|\s*\|\s*забронировать.*)', '', clean_title, flags=re.I).strip()

        # Очищаем от многострочности и лишних префиксов
        if '\n' in name:
            lines = [ln.strip() for ln in name.splitlines() if ln.strip() and 'ozon' not in ln.lower()]
            name = lines[-1] if lines else name.replace('\n', ' ')
        name = re.sub(r'^[\s\-–—]+', '', name).strip()

        return name, loc.strip()

    def search_mailru(self, hotel_name, city="", address="", seen=None, max_queries=3):
        """Поиск прямых ссылок Ozon Travel через Mail.ru (go.mail.ru/search)."""
        if not self._ensure_alive():
            return []
        seen = seen if seen is not None else set()
        candidates = []

        name_clean = clean_accommodation_name(hotel_name)
        short_words = [w for w in name_clean.split() if len(w) > 1][:4]
        short_name = " ".join(short_words) if short_words else name_clean
        name_no_num = re.sub(r'\s+\d+$', '', short_name or '').strip()

        addr_short = ""
        if address:
            a_tmp = re.sub(r'\b(улица|ул\.?|проспект|пр-т|пр\.?|переулок|пер\.?|проезд|шоссе|набережная|наб\.?|бульвар|б-р|д\.?|дом|корпус|корп\.?|строение|стр\.?|литера|лит\.?|россия|russia)\b', ' ', address, flags=re.I)
            if city:
                a_tmp = re.sub(re.escape(city), ' ', a_tmp, flags=re.I)
            a_tmp = re.sub(r'\s+', ' ', a_tmp).strip(' ,')
            addr_words = a_tmp.split()[:4]
            if addr_words:
                addr_short = " ".join(addr_words)

        m_queries = []
        for mq in [
            f"{short_name or hotel_name} {addr_short} {city} ozon.ru/travel".strip(),
            f"{addr_short} {city} ozon.ru/travel".strip() if addr_short else "",
            f"{hotel_name} {city} ozon.ru/travel".strip(),
            f"{name_no_num} {city} ozon.ru/travel".strip() if (name_no_num and name_no_num != short_name) else "",
        ]:
            mqs = re.sub(r'\s+', ' ', mq).strip()
            if mqs and len(mqs) >= 15 and mqs.lower() not in [x.lower() for x in m_queries]:
                m_queries.append(mqs)

        for mq in m_queries[:max_queries]:
            try:
                with BrowserOzonSearcher._search_lock:
                    self._pace('mailru', 0.8, 1.5, streak=min(1, self._search_consecutive_blocks))
                    url_m = f"https://go.mail.ru/search?q={urllib.parse.quote(mq)}"
                    # Сбрасываем на about:blank чтобы не прочитать старый iframe от предыдущего запроса
                    try:
                        self.page.goto('about:blank', timeout=3000)
                    except Exception:
                        pass
                    resp = self.page.goto(url_m, timeout=12000, wait_until='domcontentloaded')
                    if resp and resp.status in (403, 429, 503):
                        self._search_consecutive_blocks += 1
                        logger.warning(f"⚠ Mail.ru ограничил запросы (HTTP {resp.status}).")
                        break
                    self.page.wait_for_timeout(1300)
                    try:
                        btn = self.page.locator("button:has-text('Принять все'), a:has-text('Принять все')").first
                        if btn.is_visible(timeout=350):
                            btn.click()
                            self.page.wait_for_timeout(500)
                    except Exception:
                        pass
                    low_h = (self.page.content() or '')[:5000].lower()
                    frame_captcha = False
                    for fr in self.page.frames:
                        try:
                            fu = (fr.url or '').lower()
                            ft = (fr.title() or '').lower()
                            if 'showcaptcha' in fu or 'captcha' in fu or 'проверка' in ft or 'робот' in ft:
                                frame_captcha = True
                                break
                            fb = (fr.evaluate("() => (document.body ? document.body.innerText : '').slice(0, 1200)") or '').lower()
                            if 'подтвердите, что запросы отправляли вы' in fb or 'вы не робот' in fb or 'smartcaptcha' in fb:
                                frame_captcha = True
                                break
                        except Exception:
                            pass
                    if frame_captcha or 'captcha' in low_h or 'проверка' in (self.page.title() or '').lower():
                        self._search_consecutive_blocks += 1
                        self._show_window()
                        logger.warning("🛡️ Mail.ru / Яндекс запросил капчу! Окно браузера открыто — пройдите проверку (ожидание до 90с)...")
                        solved = False
                        for _ in range(90):
                            self.page.wait_for_timeout(1000)
                            still_cap = False
                            for fr in self.page.frames:
                                try:
                                    fu = (fr.url or '').lower()
                                    if 'showcaptcha' in fu or 'captcha' in fu:
                                        still_cap = True
                                        break
                                except Exception:
                                    pass
                            if not still_cap and 'captcha' not in (self.page.title() or '').lower():
                                solved = True
                                break
                        self._hide_window()
                        if not solved:
                            logger.warning("⏱ Капча Mail.ru не пройдена за 90с.")
                            break
                        self.page.wait_for_timeout(1200)
                    self._search_consecutive_blocks = 0
                    raw_m = []
                    for fr in self.page.frames:
                        try:
                            fr_items = fr.evaluate(r"""() => {
                                const res = [];
                                document.querySelectorAll('a[href*="ozon.ru/travel/hotels/product"]').forEach(a => {
                                    const card = a.closest('li, div.serp-item, div.result, div[class*="Result"], div[class*="Organic"]') || a.parentElement;
                                    res.push({href: a.href, title: a.innerText || '', text: card ? card.innerText : ''});
                                });
                                return res;
                            }""")
                            if fr_items:
                                raw_m.extend(fr_items)
                        except Exception:
                            pass
                for item in raw_m:
                    clean_u = self._clean_ozon_url(item['href'])
                    if clean_u and clean_u not in seen:
                        seen.add(clean_u)
                        name, loc = self._parse_candidate_text(item['title'], item['text'])
                        candidates.append({
                            'url': clean_u,
                            'name': name or item['title'],
                            'location': loc,
                            'snippet': item['text'],
                            'source': 'browser_mailru'
                        })
                if (len(candidates) >= 3) or (len(candidates) >= 2 and mq != m_queries[0]):
                    break
            except Exception as e:
                logger.debug(f"Mail.ru search error for query '{mq}': {e}")
        return candidates

    def search_candidates(self, hotel_name, city=None, address=None):
        cache_key = f"v5|{normalize_text(hotel_name)}|{normalize_text(city or '')}|{normalize_text(address or '')}"
        cached = self.cache.get_search(cache_key)
        if cached:
            return cached

        if not self._ensure_alive():
            return []

        candidates = []
        seen = set()

        queries = []
        name_clean = clean_accommodation_name(hotel_name)
        short_words = [w for w in name_clean.split() if len(w) > 1][:3]
        short_name = " ".join(short_words) if short_words else name_clean

        # Короткий адрес (улица + номер дома) — критически важен для поиска квартир/апартов
        addr_short = ""
        if address:
            a_tmp = re.sub(r'\b(улица|ул\.?|проспект|пр-т|пр\.?|переулок|пер\.?|проезд|шоссе|набережная|наб\.?|бульвар|б-р|д\.?|дом|корпус|корп\.?|строение|стр\.?|литера|лит\.?|россия|russia)\b', ' ', address, flags=re.I)
            if city:
                a_tmp = re.sub(re.escape(city), ' ', a_tmp, flags=re.I)
            a_tmp = re.sub(r'\s+', ' ', a_tmp).strip(' ,')
            addr_words = a_tmp.split()[:4]
            if addr_words:
                addr_short = " ".join(addr_words)

        is_apt_kw = any(w in (hotel_name or '').lower() for w in (
            'квартир', 'апарт', 'студи', 'лофт', 'жилое помещение', 'дом ', 'коттедж', 'комнат', 'flat', 'apart', 'studio'
        ))
        if city:
            if addr_short:
                queries.append(f"{short_name or hotel_name} {addr_short} {city} site:ozon.ru")
            if is_apt_kw and hotel_name:
                queries.append(f"{hotel_name} {addr_short} {city} site:ozon.ru".strip())
            if f"{short_name or hotel_name} {city} site:ozon.ru" not in queries:
                queries.append(f"{short_name or hotel_name} {city} site:ozon.ru")
            if addr_short:
                queries.append(f"{addr_short} {city} site:ozon.ru")
            queries.append(f"{hotel_name} {addr_short} {city} Озон".strip())
        else:
            if addr_short:
                queries.append(f"{short_name or hotel_name} {addr_short} site:ozon.ru")
            if is_apt_kw and hotel_name:
                queries.append(f"{hotel_name} site:ozon.ru")
            if f"{short_name or hotel_name} site:ozon.ru" not in queries:
                queries.append(f"{short_name or hotel_name} site:ozon.ru")
            if addr_short:
                queries.append(f"{addr_short} site:ozon.ru")
            if name_clean and name_clean != hotel_name:
                queries.append(f"{name_clean} Озон")
        if short_name and city:
            queries.append(f"{short_name} site:ozon.ru")

        # Двуязычные запросы: максимум 2, только если основной язык ничего не дал
        alt_queries = []
        if has_latin(hotel_name) or has_latin(city):
            name_ru = to_russian_variant(short_name or name_clean or hotel_name)
            city_ru = translate_city_ru(city) if city else ""
            if name_ru and city_ru:
                alt_queries.append(f"{name_ru} {city_ru} site:ozon.ru")
            elif name_ru:
                alt_queries.append(f"{name_ru} site:ozon.ru")

        if has_cyrillic(hotel_name) or has_cyrillic(city):
            name_en = to_english_variant(short_name or name_clean or hotel_name)
            city_en = translate_city_en(city) if city else ""
            if name_en and city_en:
                alt_queries.append(f"{name_en} {city_en} site:ozon.ru")
            elif name_en:
                alt_queries.append(f"{name_en} site:ozon.ru")

        seen_q = set(q.lower() for q in queries)
        unique_alt = []
        for aq in alt_queries:
            if aq.strip() and aq.lower() not in seen_q:
                seen_q.add(aq.lower())
                unique_alt.append(aq)

        ddg_blocked = False
        yahoo_blocked = False

        def _is_search_blocked(title_str, html_str):
            low_t = (title_str or '').lower()
            low_h = (html_str or '')[:5000].lower()
            return (
                'anomaly.js' in low_h
                or 'bots use duckduckgo' in low_h
                or 'too many requests' in low_h
                or '429' in low_t
                or 'captcha' in low_h
                or 'robot' in low_t
            )

        def _search_ddg(q_list, min_queries=1):
            nonlocal ddg_blocked
            for q_idx, q in enumerate(q_list):
                if ddg_blocked:
                    break
                try:
                    with BrowserOzonSearcher._search_lock:
                        self._pace('ddg', 2.0, 3.8, streak=self._search_consecutive_blocks)
                        url_ddg = f"https://duckduckgo.com/?q={urllib.parse.quote(q)}"
                        resp = self.page.goto(url_ddg, timeout=10000, wait_until='domcontentloaded')
                        if resp and resp.status in (403, 429, 503):
                            ddg_blocked = True
                            self._search_consecutive_blocks += 1
                            logger.warning(f"⚠ DuckDuckGo ограничил запросы (HTTP {resp.status}). Переключаемся/замедляемся.")
                            break
                        try:
                            self.page.wait_for_selector('article', timeout=2500)
                        except Exception:
                            self.page.wait_for_timeout(700)

                        if _is_search_blocked(self.page.title(), self.page.content()):
                            ddg_blocked = True
                            self._search_consecutive_blocks += 1
                            logger.warning("⚠ DuckDuckGo показал антибот-проверку. Останавливаем DDG для этой строки.")
                            break

                        self._search_consecutive_blocks = 0
                        js = r"""() => {
                            const results = [];
                            const seenUrls = new Set();
                            document.querySelectorAll('article').forEach(art => {
                                const a = art.querySelector('a[href*="ozon.ru/travel/hotels/product/"]');
                                if (a) {
                                    let href = a.href.split('?')[0].replace(/\/+$/, '');
                                    href = href.replace(/\/(reviews|photos|about)$/, '') + '/';
                                    if (!seenUrls.has(href)) {
                                        seenUrls.add(href);
                                        const titleElem = art.querySelector('h2');
                                        results.push({
                                            href: href,
                                            title: titleElem ? titleElem.innerText : a.innerText,
                                            text: art.innerText
                                        });
                                    }
                                }
                            });
                            return results;
                        }"""
                        raw_items = self.page.evaluate(js)

                    for item in raw_items:
                        clean_u = self._clean_ozon_url(item['href'])
                        if clean_u and clean_u not in seen:
                            seen.add(clean_u)
                            name, loc = self._parse_candidate_text(item['title'], item['text'])
                            candidates.append({
                                'url': clean_u,
                                'name': name or item['title'],
                                'location': loc,
                                'snippet': item['text'],
                                'source': 'browser_ddg'
                            })

                    if (q_idx + 1) >= min_queries and len(candidates) >= 4:
                        break
                except Exception as e:
                    logger.debug(f"Browser search error for query '{q}': {e}")

        # 1. Основной поиск через Mail.ru (отлично находит российские квартиры и апартаменты)
        mail_cands = self.search_mailru(hotel_name, city=city or "", address=address or "", seen=seen, max_queries=3)
        candidates.extend(mail_cands)

        # 2. Добор через DuckDuckGo только если Mail.ru ничего не нашел (чтобы не тратить лишние 15-20с на строку)
        if len(candidates) == 0:
            _search_ddg(queries[:2], min_queries=1)

        if len(candidates) == 0 and unique_alt and not ddg_blocked:
            _search_ddg(unique_alt[:2])

        # Fallback: 1 запрос через Yahoo, если DDG не нашел кандидатов
        if len(candidates) == 0:
            yah_queries = queries[:1]
            for q in yah_queries:
                try:
                    with BrowserOzonSearcher._search_lock:
                        self._pace('yahoo', 2.2, 4.0, streak=self._search_consecutive_blocks)
                        url_yah = f"https://search.yahoo.com/search?p={urllib.parse.quote(q)}"
                        resp = self.page.goto(url_yah, timeout=12000, wait_until='domcontentloaded')
                        if resp and resp.status in (403, 429, 503):
                            yahoo_blocked = True
                            self._search_consecutive_blocks += 1
                            logger.warning(f"⚠ Yahoo ограничил запросы (HTTP {resp.status}).")
                            break
                        self.page.wait_for_timeout(1200)
                        if _is_search_blocked(self.page.title(), self.page.content()):
                            yahoo_blocked = True
                            self._search_consecutive_blocks += 1
                            logger.warning("⚠ Yahoo показал капчу/ограничение.")
                            break
                        self._search_consecutive_blocks = 0
                        js_yah = r"""() => {
                            const results = [];
                            document.querySelectorAll('div.algo, li div.dd').forEach(art => {
                                const a = art.querySelector('a[href*="ozon.ru"]');
                                if (a && (a.href.includes('ozon.ru/travel/hotels/product/') || a.href.includes('ozon.ru%2Ftravel%2Fhotels%2Fproduct%2F'))) {
                                    const h3 = art.querySelector('h3');
                                    results.push({
                                        href: a.href,
                                        title: h3 ? h3.innerText : a.innerText,
                                        text: art.innerText
                                    });
                                }
                            });
                            return results;
                        }"""
                        raw_yah = self.page.evaluate(js_yah)
                    for item in raw_yah:
                        clean_u = self._clean_ozon_url(item['href'])
                        if clean_u and clean_u not in seen:
                            seen.add(clean_u)
                            name, loc = self._parse_candidate_text(item['title'], item['text'])
                            candidates.append({
                                'url': clean_u,
                                'name': name or item['title'],
                                'location': loc,
                                'snippet': item['text'],
                                'source': 'browser_yahoo'
                            })
                    if len(candidates) >= 2:
                        break
                except Exception as e:
                    logger.debug(f"Yahoo search error for query '{q}': {e}")

        if candidates:
            self.cache.set_search(cache_key, candidates)

        return candidates

    def search_ozon_fullname(self, hotel_name, city="", address="", seen=None):
        """
        Прямой поиск квартиры/апартаментов на ozon.ru/travel/hotels по связке адрес + название + город
        через встроенный автокомплит Ozon.
        """
        if not self._ensure_alive():
            return []
        seen = seen or set()
        short_addr = ""
        if address:
            ac = re.sub(r'^(?:россия|russia|г\.|город)\s*,?\s*', '', str(address), flags=re.I)
            ac = re.sub(r'\b(?:ул\.?|улица|пр-т|пр\.?|проспект|пер\.?|переулок|б-р|бульвар|д\.?|дом|корп\.?|к\.)\b', ' ', ac, flags=re.I)
            ac = re.sub(r'\b[А-ЯЁ]\.', ' ', ac)
            words = [w.strip('.,') for w in ac.split() if len(w.strip('.,')) >= 2 and w.strip('.,').lower() != (city or '').lower()]
            short_addr = ' '.join(words[:3])
        short_n = clean_accommodation_name(hotel_name)
        name_no_num = re.sub(r'\s+\d+$', '', short_n or '').strip()

        oz_queries = []
        for q in [
            f"{short_n or hotel_name} {short_addr} {city}".strip(),
            f"{hotel_name} {city}".strip(),
            f"{short_addr} {city}".strip(),
            f"{name_no_num} {city}".strip() if (name_no_num and name_no_num != short_n) else "",
            hotel_name,
        ]:
            qs = re.sub(r'\s+', ' ', (q or '').strip())
            if qs and len(qs) >= 3 and qs.lower() not in [x.lower() for x in oz_queries]:
                oz_queries.append(qs)
        if not oz_queries:
            return []

        candidates = []
        try:
            with BrowserOzonSearcher._search_lock:
                self._pace('ozon', 1.5, 2.5, streak=self._ozon_consecutive_blocks)
                if 'ozon.ru/travel/hotels' not in (self.page.url or ''):
                    self.page.goto('https://www.ozon.ru/travel/hotels/', timeout=14000, wait_until='domcontentloaded')
                    self.page.wait_for_timeout(1100)
                ac_items = self.page.evaluate("""async (queries) => {
                    const out = [];
                    for (const q of queries) {
                        try {
                            const resp = await fetch('/api/composer-api.bx/_action/v2/hotelsSearchLocationAutocompleteV3', {
                                method: 'POST',
                                headers: {'Content-Type': 'application/json'},
                                body: JSON.stringify({
                                    from: '/travel/hotels/', from_banner: '', history_limit_param: '3',
                                    is_new_suggestions_enabled_param: 'true', is_on_serp: 'false',
                                    is_search_history_enabled: 'true', popular_and_history_limit_param: '7',
                                    search: q
                                })
                            });
                            if (!resp.ok) continue;
                            const data = await resp.json();
                            for (const blk of (data?.data?.cellBlocks || [])) {
                                const btitle = (blk?.title?.text || '').toLowerCase();
                                for (const c of (blk?.cells || [])) {
                                    const ds = c?.dsCell || {};
                                    const nm = ds?.centerBlock?.title?.text || '';
                                    const sub = ds?.centerBlock?.subtitle?.text || '';
                                    const initStr = ds?.common?.action?.params?.initialValue || '{}';
                                    let iv = {}; try { iv = JSON.parse(initStr); } catch {}
                                    if (iv.ID && iv.CityID && (btitle.includes('отел') || (iv.ID !== iv.CityID && sub))) {
                                        out.push({q, name: nm, sub, id: String(iv.ID), cityId: String(iv.CityID)});
                                    }
                                }
                            }
                        } catch {}
                    }
                    return out;
                }""", oz_queries) or []

            city_norm = normalize_text(city)
            by_id = {}
            for it in ac_items:
                if it['id'] in by_id:
                    continue
                s_name = compare_names(hotel_name, it['name'])
                s_addr = compare_addresses(address, it['sub']) if address else 0.0
                s_city = 0.25 if (city_norm and city_norm in normalize_text(it['sub'])) else 0.0
                h_a = extract_house_numbers(address)
                h_b = extract_house_numbers(it['sub'])
                if h_a and h_b and not (set(h_a) & set(h_b)):
                    continue
                if s_name < 0.30 and s_addr < 0.45:
                    continue
                it['_rank'] = s_name + s_addr + s_city
                by_id[it['id']] = it
            picked = sorted(by_id.values(), key=lambda x: x['_rank'], reverse=True)[:2]

            for it in picked:
                try:
                    with BrowserOzonSearcher._search_lock:
                        self._pace('ozon', 1.8, 3.0, streak=self._ozon_consecutive_blocks)
                        self.page.goto('https://www.ozon.ru/travel/hotels/', timeout=14000, wait_until='domcontentloaded')
                        self.page.wait_for_timeout(1000)
                        inp = self.page.locator('input[class*="travel_"]').first
                        inp.click()
                        self.page.keyboard.type(it['q'], delay=15)
                        self.page.wait_for_timeout(1100)
                        loc = self.page.get_by_text(it['name'], exact=True).first
                        if not loc.is_visible(timeout=1000):
                            loc = self.page.get_by_text(it['name'][:28]).first
                        if loc.is_visible(timeout=800):
                            loc.click()
                            self.page.wait_for_timeout(200)
                            self.page.keyboard.press('Escape')
                            self.page.wait_for_timeout(150)
                            self.page.get_by_role('button', name='Найти').first.click(force=True)
                            try:
                                self.page.wait_for_url('**/travel/hotels/product/**', timeout=4500)
                            except Exception:
                                self.page.wait_for_timeout(1200)
                            if '/travel/hotels/product/' in (self.page.url or ''):
                                cu = self._build_full_ozon_url(self.page.url, city_id=it['cityId'], hotel_id=it['id'])
                                if cu not in seen:
                                    seen.add(cu)
                                    candidates.append({'url': cu, 'name': it['name'], 'location': it['sub'], 'snippet': it['sub'], 'source': 'ozon_fullname'})
                except Exception:
                    pass
        except Exception as e:
            logger.debug(f"Ozon fullname search error: {e}")
        return candidates

    def extract_ozon_page_details(self, ozon_url):
        """
        Загружает страницу отеля Ozon и извлекает название, адрес, гео, фото,
        а также обязательные параметры cityOrRegionId и hotelId для формирования полной ссылки.
        """
        canonical_key = self._build_full_ozon_url(ozon_url).split('?')[0]
        cached = self.cache.get_ozon_page(canonical_key)
        if cached is not None and (cached.get('is_404') or (cached.get('cityOrRegionId') and cached.get('hotelId'))):
            return cached

        if not _is_safe_public_url(ozon_url, allowed_host_suffixes=('ozon.ru',)):
            return None

        if not self._ensure_alive():
            return None

        try:
            with BrowserOzonSearcher._search_lock:
                # Щадящая пауза без разгона задержек
                self._pace('ozon', 0.9, 1.7, streak=min(1, self._ozon_consecutive_blocks))

                # Сбрасываем возможный отложенный редирект Mail.ru перед переходом на Ozon
                if 'mail.ru' in (self.page.url or ''):
                    try:
                        self.page.goto('about:blank', timeout=2500)
                    except Exception:
                        pass

                goto_timeout = 14000
                try:
                    self.page.goto(ozon_url, timeout=goto_timeout, wait_until='domcontentloaded')
                    if 'ozon.ru' not in (self.page.url or ''):
                        self.page.wait_for_timeout(500)
                        self.page.goto(ozon_url, timeout=goto_timeout, wait_until='domcontentloaded')
                except Exception:
                    try:
                        self.page.wait_for_timeout(800)
                        self.page.goto(ozon_url, timeout=goto_timeout, wait_until='domcontentloaded')
                    except Exception:
                        self._ozon_consecutive_blocks += 1
                        if self._ozon_consecutive_blocks >= 3:
                            raise OzonBlockedError("Сайт www.ozon.ru не отвечает 3 раза подряд (таймаут / блокировка IP/VPN).")
                        return None

                for _ in range(4):
                    title = self.page.title()
                    if 'Antibot' not in title and 'Challenge' not in title and 'Доступ ограничен' not in title:
                        break
                    self.page.wait_for_timeout(400)

                # Ждем до 4с пока прогрузятся cityOrRegionId, hotelId и фото (или 404) — быстрые страницы выходят сразу
                final_title = self.page.title()
                html = self.page.content()
                for attempt_reload in (False, True):
                    if attempt_reload:
                        # Перезагружаем только если страница совсем пустая (нет ни ID, ни фото)
                        if ('hotels-media' in html) or re.search(r'(?:cityOrRegionId|cityId)[^0-9]{1,10}\d+', html):
                            break
                        try:
                            logger.debug(f"Повторная перезагрузка страницы Ozon для догрузки ID/фото: {ozon_url}")
                            self.page.reload(timeout=goto_timeout, wait_until='domcontentloaded')
                        except Exception:
                            break
                    steps = 6 if attempt_reload else 8
                    for _ in range(steps):
                        low_chk = html[:12000].lower()
                        if 'ошибка 404' in final_title.lower() or 'такой страницы не существует' in low_chk:
                            break
                        has_city = bool(re.search(r'(?:cityOrRegionId|cityId)[^0-9]{1,10}\d+', html))
                        has_hotel = bool(re.search(r'hotelId[^0-9]{1,10}\d+', html))
                        has_media = ('hotels-media' in html)
                        if has_city and has_hotel and has_media:
                            break
                        self.page.wait_for_timeout(500)
                        final_title = self.page.title()
                        html = self.page.content()
                    if 'ошибка 404' in final_title.lower() or 'такой страницы не существует' in html[:12000].lower():
                        break
                    if re.search(r'(?:cityOrRegionId|cityId)[^0-9]{1,10}\d+', html) and re.search(r'hotelId[^0-9]{1,10}\d+', html):
                        break

                # Если Ozon показал капчу / Antibot Challenge Page — показываем окно браузера пользователю!
                low_ft = (final_title or '').lower()
                low_h5 = (html or '')[:6000].lower()
                is_challenge = (
                    "antibot" in low_ft
                    or "challenge" in low_ft
                    or "доступ ограничен" in low_ft
                    or "робот" in low_ft
                    or "подтвердите" in low_ft
                    or "abt-challenge" in low_h5
                    or "fab_chlg" in low_h5
                    or "captcha" in low_h5
                )
                if is_challenge:
                    self._show_window()
                    logger.warning("🛡️ Ozon запросил проверку / капчу! Окно браузера выведено на экран — пройдите проверку в браузере, программа продолжит автоматически...")
                    passed = False
                    for _ in range(120):
                        self.page.wait_for_timeout(1000)
                        try:
                            t_now = self.page.title()
                            h_now = self.page.content()
                            if (
                                "Antibot" not in t_now
                                and "Challenge" not in t_now
                                and "Доступ ограничен" not in t_now
                                and "abt-challenge" not in h_now[:5000]
                                and len(t_now) > 5
                            ):
                                passed = True
                                final_title = t_now
                                html = h_now
                                break
                        except Exception:
                            pass
                    self._hide_window()
                    if not passed:
                        self._ozon_consecutive_blocks += 1
                        logger.warning("⏱ Время ожидания проверки (120с) истекло.")
                        if self._ozon_consecutive_blocks >= 3:
                            raise OzonBlockedError("Ozon запрашивает проверку 3 раза подряд — требуется смена VPN/IP или пауза.")
                        return None
                    logger.info("✅ Проверка Ozon пройдена, cookies сохранены! Продолжаем работу...")

                if (
                    "Похоже, нет соединения" in final_title
                    or "Не удается получить доступ" in final_title
                    or "ERR_" in final_title
                    or len(final_title) < 5
                    or 'Не удается получить доступ к сайту' in html[:3000]
                    or 'ERR_TIMED_OUT' in html[:3000]
                ):
                    self._ozon_consecutive_blocks += 1
                    if self._ozon_consecutive_blocks >= 3:
                        raise OzonBlockedError("Потеряно соединение с www.ozon.ru (3 сбоя подряд).")
                    return None

            if 'Ошибка 404' in final_title or 'такой страницы не существует' in final_title or 'такой страницы не существует' in html[:5000]:
                self._ozon_consecutive_blocks = 0
                return {'is_404': True}

            soup = BeautifulSoup(html, 'html.parser')

            h1 = soup.find('h1')
            name = h1.get_text(strip=True) if h1 else ""

            address = ""
            lat, lon = None, None
            images = []

            for s in soup.find_all('script', type='application/ld+json'):
                try:
                    raw_json = json.loads(s.string or '')
                    items = []
                    if isinstance(raw_json, dict):
                        items = raw_json.get('@graph', [raw_json]) if isinstance(raw_json.get('@graph'), list) else [raw_json]
                    elif isinstance(raw_json, list):
                        items = raw_json
                    for d in items:
                        if isinstance(d, dict) and d.get('@type') in ('Hotel', 'LodgingBusiness', 'Resort', 'Hostel', 'BedAndBreakfast'):
                            name = name or d.get('name', '')
                            addr_dict = d.get('address', {})
                            if isinstance(addr_dict, dict):
                                parts = []
                                for k in ('streetAddress', 'addressLocality', 'addressRegion'):
                                    v = addr_dict.get(k)
                                    if v and v not in parts:
                                        parts.append(v)
                                c = addr_dict.get('addressCountry')
                                if isinstance(c, dict) and c.get('name'):
                                    parts.append(c.get('name'))
                                elif isinstance(c, str):
                                    parts.append(c)
                                address = address or ', '.join(parts)
                            geo = d.get('geo', {})
                            if isinstance(geo, dict):
                                lat = lat if lat is not None else geo.get('latitude')
                                lon = lon if lon is not None else geo.get('longitude')
                except Exception:
                    pass

            for img in soup.find_all('img', src=True):
                src = img['src']
                if 'hotels-media' in src and _is_safe_public_url(src) and src not in images:
                    images.append(src)

            # Извлекаем обязательные параметры cityOrRegionId и hotelId (включая редирект/history.replaceState)
            parsed_u = urllib.parse.urlparse(self.page.url or ozon_url)
            qs_u = urllib.parse.parse_qs(parsed_u.query)
            city_id = qs_u.get('cityOrRegionId', [None])[0]
            hotel_id = qs_u.get('hotelId', [None])[0]

            if not city_id:
                m_city = re.search(r'(?:cityOrRegionId|cityId)[^0-9]{1,10}(\d+)', html)
                if m_city:
                    city_id = m_city.group(1)
            if not hotel_id:
                m_hotel = re.search(r'hotelId[^0-9]{1,10}(\d+)', html)
                if m_hotel:
                    hotel_id = m_hotel.group(1)

            if not city_id and not hotel_id and not images and not name:
                self._ozon_consecutive_blocks += 1
                logger.warning(f"⚠ Ozon вернул пустую страницу без данных (title='{final_title[:60]}'). Сбой #{self._ozon_consecutive_blocks}")
                if self._ozon_consecutive_blocks >= 3:
                    raise OzonBlockedError(f"Ozon отдаёт пустые страницы/блок 3 раза подряд (title='{final_title[:50]}'). Пройдите проверку или сделайте паузу.")
                return None

            self._ozon_consecutive_blocks = 0
            full_ozon_url = self._build_full_ozon_url(ozon_url, city_id=city_id, hotel_id=hotel_id)

            details = {
                'url': full_ozon_url,
                'name': name.strip(),
                'address': address.strip(),
                'latitude': lat,
                'longitude': lon,
                'images': images[:8],
                'cityOrRegionId': city_id,
                'hotelId': hotel_id,
                'source': 'direct_dom'
            }
            if city_id and hotel_id:
                self.cache.set_ozon_page(canonical_key, details)
            return details
        except OzonBlockedError:
            raise
        except Exception as e:
            logger.debug(f"Ошибка загрузки страницы Ozon: {e}")
            return None


# ==============================================================================
# ДВИЖОК СОПОСТАВЛЕНИЯ (MATCH ENGINE OZON)
# ==============================================================================

class MatchEngineOzon:
    """
    Интеллектуальное сопоставление данных Островка и Ozon:
    1. Фотографии: dHash и цветовой профиль.
    2. Координаты и карта: расстояние Гаверсинуса <= 250м.
    3. Точный адрес: совпадение улицы и номера дома.
    4. Название: совпадение брендовых слов и нормализованных токенов.
    """
    def __init__(self, browser_searcher=None):
        self.browser_searcher = browser_searcher
        self.image_cache = {}
        self._img_lock = threading.Lock()
        self._thread_local = threading.local()
        self._sessions = []
        self._sessions_lock = threading.Lock()

    def _get_image_session(self):
        sess = getattr(self._thread_local, 'session', None)
        if sess is None:
            sess = requests.Session()
            sess.headers.update({
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36'
            })
            self._thread_local.session = sess
            with self._sessions_lock:
                self._sessions.append(sess)
        return sess

    def close(self):
        with self._sessions_lock:
            for s in self._sessions:
                try:
                    s.close()
                except Exception:
                    pass
            self._sessions.clear()

    def _get_image_features(self, img_url):
        if not img_url or not _is_safe_public_url(img_url):
            return None
        with self._img_lock:
            if img_url in self.image_cache:
                return self.image_cache[img_url]
        try:
            r = self._get_image_session().get(img_url, timeout=6, stream=True, allow_redirects=False)
            if r.status_code == 200:
                ctype = (r.headers.get('Content-Type') or '').lower()
                if ctype and not ctype.startswith('image/'):
                    return None
                cl = r.headers.get('Content-Length')
                if cl and cl.isdigit() and int(cl) > 5 * 1024 * 1024:
                    return None
                chunks = []
                total = 0
                for chunk in r.iter_content(chunk_size=65536):
                    total += len(chunk)
                    if total > 5 * 1024 * 1024:
                        return None
                    chunks.append(chunk)
                feat = compute_photo_features(b''.join(chunks))
                with self._img_lock:
                    self.image_cache[img_url] = feat
                return feat
        except Exception:
            pass
        return None

    def evaluate_match(self, ostrovok_data, candidate):
        """
        Оценивает пару (Ostrovok, Ozon Candidate).
        Возвращает: (is_match: bool, score: float, ozon_details: dict, match_reason: str)
        """
        ozon_url = candidate['url']
        ozon_name = candidate.get('name', '')
        ozon_loc = candidate.get('location', '')

        # 1. Попытка получить прямые данные Ozon (DOM / JSON-LD / Координаты / Фото)
        ozon_details = None
        if self.browser_searcher:
            ozon_details = self.browser_searcher.extract_ozon_page_details(ozon_url)

        if ozon_details and ozon_details.get('is_404'):
            return False, 0.0, None, "Страница удалена (404 на Ozon)"

        loc_parts = []
        if ostrovok_data.get('address'):
            loc_parts.append(ostrovok_data['address'])
        if ozon_loc and ozon_loc not in str(ostrovok_data.get('address')):
            loc_parts.append(ozon_loc)
        fallback_addr = ", ".join(loc_parts)

        if not ozon_details:
            return False, 0.0, {
                'url': ozon_url,
                'name': ozon_name,
                'address': fallback_addr,
                'latitude': None,
                'longitude': None,
                'images': [],
                'source': 'search_snippet'
            }, "Страница Ozon не загрузилась"
        else:
            if not ozon_details.get('cityOrRegionId') or not ozon_details.get('hotelId'):
                if not ozon_details.get('images'):
                    return False, 0.0, ozon_details, "Страница Ozon не догрузилась (нет ID и фото)"
            if not ozon_details.get('name'):
                ozon_details['name'] = ozon_name
            if not ozon_details.get('address'):
                ozon_details['address'] = fallback_addr

        # 2. Сравнение названий
        name_sim = compare_names(ostrovok_data.get('name', ''), ozon_details.get('name', ''))

        # 3. Сравнение координат (Карта)
        dist_m = None
        lat1, lon1 = ostrovok_data.get('latitude'), ostrovok_data.get('longitude')
        lat2, lon2 = ozon_details.get('latitude'), ozon_details.get('longitude')
        if lat1 is not None and lon1 is not None and lat2 is not None and lon2 is not None:
            dist_m = haversine_distance_meters(lat1, lon1, lat2, lon2)

        # 4. Сравнение адресов
        addr_sim = compare_addresses(ostrovok_data.get('address', ''), ozon_details.get('address', ''))

        # Проверка совпадения города / региона
        ostr_city = normalize_text(ostrovok_data.get('city', ''))
        cand_loc = normalize_text(ozon_loc or ozon_details.get('address', ''))
        city_match = (
            (ostr_city and ostr_city in cand_loc) or
            (cand_loc and cand_loc in ostr_city) or
            addr_sim >= 0.40 or
            not ostr_city
        )

        # 5. Сравнение фотографий (всегда проверяем, до 12 фото с каждой стороны, параллельно)
        photo_sim = 0.0
        ostr_imgs = ostrovok_data.get('images', [])[:12]
        ozon_imgs = ozon_details.get('images', [])[:12]
        if ostr_imgs and ozon_imgs:
            with ThreadPoolExecutor(max_workers=6) as pool:
                f_ostr = [pool.submit(self._get_image_features, u) for u in ostr_imgs]
                f_ozon = [pool.submit(self._get_image_features, u) for u in ozon_imgs]
                ostr_feats = [f for fut in f_ostr if (f := fut.result())]
                ozon_feats = [f for fut in f_ozon if (f := fut.result())]
            if ostr_feats and ozon_feats:
                photo_sim = compare_photo_sets(ostr_feats, ozon_feats)

        # Защита от ложных совпадений по бренду или разным домам/улицам (Володарского 50 != Свердловская 141)
        far_apart = (dist_m is not None and dist_m > 800.0)
        addr_conflict = False
        h1_list = extract_house_numbers(ostrovok_data.get('address', '') or ostrovok_data.get('name', ''))
        h2_list = extract_house_numbers(ozon_details.get('address', '') or ozon_details.get('name', ''))
        if h1_list and h2_list and not (set(h1_list) & set(h2_list)):
            addr_conflict = True
        street_conflict = bool(
            ostrovok_data.get('address') and ozon_details.get('address')
            and addr_sim < 0.30 and name_sim < 0.50
        )
        # Конфликт номеров квартир/корпусов в названии (например: Кировский 2 vs Кировский 3, 1405 vs 1130)
        house_nums_all = set(h1_list) | set(h2_list)
        u1 = {n for n in re.findall(r'\b\d+\b', ostrovok_data.get('name', '')) if n not in house_nums_all}
        u2 = {n for n in re.findall(r'\b\d+\b', ozon_details.get('name', '')) if n not in house_nums_all}
        unit_conflict = bool(u1 and u2 and not (u1 & u2))

        is_apt_obj = any(w in (ostrovok_data.get('name', '') + ' ' + ozon_details.get('name', '')).lower() for w in (
            'квартир', 'апарт', 'студи', 'лофт', 'жилое помещение', 'комнат', 'flat', 'apart', 'studio'
        ))
        is_match = False
        reasons = []

        # Правило 1 (ПРИОРИТЕТ ДЛЯ КВАРТИР): Совпадение по ФОТО с учетом обрезки и ракурсов (даже если название другое!)
        if photo_sim >= 0.85 and not addr_conflict and not street_conflict and (not unit_conflict or photo_sim >= 0.90):
            if not far_apart or photo_sim >= 0.92:
                is_match = True
                reasons.append(f"ФОТО: {photo_sim*100:.0f}%")
        elif is_apt_obj and photo_sim >= 0.78 and not addr_conflict and not street_conflict and not unit_conflict:
            if city_match or addr_sim >= 0.25 or (dist_m is not None and dist_m <= 1500) or name_sim >= 0.20:
                is_match = True
                reasons.append(f"ФОТО (квартира): {photo_sim*100:.0f}%")

        # Правило 2: Фото (>= 72% с учетом ракурса/обрезки) + точный адрес или координаты (<= 200 м)
        if not is_match and not addr_conflict and not street_conflict and not unit_conflict:
            if (photo_sim >= 0.72 or (photo_sim >= 0.65 and name_sim >= 0.35)) and (addr_sim >= 0.75 or (dist_m is not None and dist_m <= 200.0)):
                is_match = True
                reasons.append(f"ФОТО: {photo_sim*100:.0f}% + Адрес/Карта")

        # Правило 3: Точные координаты / карта (<= 250 метров) — требует подтверждения ФОТО или НАЗВАНИЕМ
        if dist_m is not None and dist_m <= 250.0 and not unit_conflict:
            if photo_sim >= 0.78 or name_sim >= 0.55 or (addr_sim >= 0.75 and name_sim >= 0.40):
                is_match = True
                reasons.append(f"Карта/Координаты: {dist_m:.0f}м")

        # Правило 4: Точный адрес (улица + дом >= 75%) + Название
        if addr_sim >= 0.75 and name_sim >= 0.45 and not far_apart and not unit_conflict:
            is_match = True
            reasons.append(f"Адрес: {addr_sim*100:.0f}% + Имя: {name_sim*100:.0f}%")

        # Правило 5: Совпадение названия (>= 55%) + Город / Локация
        if city_match and name_sim >= 0.55 and not far_apart and not addr_conflict and not unit_conflict:
            is_match = True
            reasons.append(f"Имя: {name_sim*100:.0f}% + Локация")

        # Правило 6: Высокое сходство названий (>= 85%)
        if name_sim >= 0.85 and not far_apart and not addr_conflict and not unit_conflict:
            is_match = True
            reasons.append(f"Имя: {name_sim*100:.0f}%")

        # Защита: если фото есть у обоих объектов — требуем >= 65% (или >= 90% при конфликте номеров),
        # за исключением случаев полного совпадения и названия (>= 85%), и точного адреса (>= 75%) без конфликтов
        exact_name_and_addr = (name_sim >= 0.85 and addr_sim >= 0.75 and not addr_conflict and not street_conflict and not unit_conflict and not far_apart)
        req_photo = 0.90 if unit_conflict else 0.65
        if is_match and ostr_imgs and ozon_imgs and photo_sim < req_photo and not exact_name_and_addr:
            is_match = False
            reasons = [f"Отклонено: фото {photo_sim*100:.0f}% < {int(req_photo*100)}%"]

        photo_weighted = photo_sim * 1.15 if photo_sim >= 0.65 else photo_sim * 0.8
        coord_score = 0.90 if (dist_m is not None and dist_m <= 250 and (photo_sim >= 0.62 or name_sim >= 0.55)) else 0.0
        final_score = min(1.0, max(photo_weighted, coord_score, name_sim * 0.95))
        reason_str = ", ".join(reasons) if reasons else "Недостаточно совпадений"

        return is_match, final_score, ozon_details, reason_str


# ==============================================================================
# ОБРАБОТЧИК ФАЙЛОВ EXCEL (EXCEL PROCESSOR OZON)
# ==============================================================================

def extract_cell_url(cell):
    if hasattr(cell, 'hyperlink') and cell.hyperlink:
        if hasattr(cell.hyperlink, 'target') and cell.hyperlink.target:
            return str(cell.hyperlink.target).strip()
        if isinstance(cell.hyperlink, str) and cell.hyperlink.strip():
            return cell.hyperlink.strip()
    val = str(cell.value or '').strip()
    if not val:
        return None
    m_formula = re.search(r'HYPERLINK\s*\(\s*["\']([^"\']+)["\']', val, re.I)
    if m_formula:
        return m_formula.group(1).strip()
    m_formula_ru = re.search(r'ГИПЕРССЫЛКА\s*\(\s*["\']([^"\']+)["\']', val, re.I)
    if m_formula_ru:
        return m_formula_ru.group(1).strip()
    if 'http://' in val or 'https://' in val:
        m = re.search(r'(https?://[^\s\'"<>]+)', val)
        if m:
            return m.group(1).rstrip('",;()[]').strip()
    return None

class ExcelProcessorOzon:
    def __init__(self, log_callback=None, progress_callback=None, pause_callback=None):
        self.log_callback = log_callback or (lambda msg: None)
        self.progress_callback = progress_callback or (lambda cur, tot, st: None)
        self.pause_callback = pause_callback or (lambda reason: None)
        self.is_cancelled = False
        self._pause_event = threading.Event()
        self._pause_event.set()
        self.ostrovok = OstrovokExtractor()
        self.searcher = BrowserOzonSearcher()
        self.matcher = MatchEngineOzon(browser_searcher=self.searcher)

    def log(self, msg):
        logger.info(msg)
        if self.log_callback:
            self.log_callback(msg)

    def pause(self, reason="Пауза по запросу пользователя"):
        if self._pause_event.is_set():
            self._pause_event.clear()
            self.log(f"⏸ {reason}")
            self.pause_callback(reason)

    def resume(self):
        if not self._pause_event.is_set():
            self.searcher._ozon_consecutive_blocks = 0
            self.searcher._search_consecutive_blocks = 0
            self._pause_event.set()
            self.log("▶ Обработка возобновлена.")

    def cancel(self):
        self.is_cancelled = True
        self._pause_event.set()
        self.log("⏹ Процесс сопоставления останавливается...")

    def _wait_if_paused(self):
        while not self._pause_event.is_set() and not self.is_cancelled:
            self._pause_event.wait(timeout=0.3)

    def _save_workbook_atomic(self, wb, output_filepath):
        base_dir = os.path.dirname(output_filepath) or "."
        tmp_path = None
        try:
            fd, tmp_path = tempfile.mkstemp(prefix=".tmp_ozon_", suffix=".xlsx", dir=base_dir)
            os.close(fd)
            wb.save(tmp_path)
            os.replace(tmp_path, output_filepath)
            return True
        except Exception as e:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except Exception:
                    pass
            self.log(f"⚠ Не удалось сохранить промежуточный файл ({output_filepath}): {e}")
            return False

    def _detect_or_create_columns(self, ws):
        header_row = None
        col_map = {}

        for r in range(1, min(6, ws.max_row + 1)):
            row_vals = [str(ws.cell(r, c).value or '').strip().lower() for c in range(1, ws.max_column + 1)]
            if any(k in v for v in row_vals for k in ('островок', 'ostrovok', 'master_id', 'master id', 'url_ozon', 'hotel_name', 'fulladdress')):
                header_row = r
                break

        has_header = header_row is not None
        if has_header:
            for col_idx in range(1, ws.max_column + 1):
                val = str(ws.cell(header_row, col_idx).value or '').strip().lower()
                if val in ('master_id', 'master id', 'mid', 'id_островок', 'ostrovok id', 'ostrovok_id'):
                    col_map['master_id'] = col_idx
                elif 'островок' in val or 'ostrovok' in val:
                    if 'id' not in val or any(k in val for k in ('url', 'ссылк', 'link')):
                        col_map['ostrovok_link'] = col_idx
                elif val in ('url_ozon', 'ozon_url', 'ссылка на озон', 'url озон'):
                    col_map['url_ozon'] = col_idx
                elif val in ('hotel_name', 'название отеля', 'отель'):
                    col_map['hotel_name'] = col_idx
                elif val in ('fulladdress', 'fulladress', 'полный адрес', 'адрес'):
                    col_map['full_address'] = col_idx
                elif 'comment' in val or 'комментарий' in val:
                    col_map['comment'] = col_idx
            start_row = header_row + 1
        else:
            start_row = 1
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(1, col_idx)
                u = extract_cell_url(cell)
                val_str = str(cell.value or '').strip()
                if u and 'ostrovok.ru' in u.lower():
                    col_map['ostrovok_link'] = col_idx
                elif 'открыть отель' in val_str.lower():
                    col_map['ostrovok_link'] = col_idx
                elif val_str.isdigit() and len(val_str) >= 5 and 'master_id' not in col_map:
                    col_map['master_id'] = col_idx

        next_col = ws.max_column + 1
        bold_font = Font(name='Calibri', size=11, bold=True)
        center_align = Alignment(horizontal='center', vertical='center')

        if 'url_ozon' not in col_map:
            if has_header:
                cell = ws.cell(header_row, next_col, 'url_ozon')
                cell.font = bold_font
                cell.alignment = center_align
            col_map['url_ozon'] = next_col
            next_col += 1

        if 'hotel_name' not in col_map:
            if has_header:
                cell = ws.cell(header_row, next_col, 'hotel_name')
                cell.font = bold_font
                cell.alignment = center_align
            col_map['hotel_name'] = next_col
            next_col += 1

        if 'full_address' not in col_map:
            if has_header:
                cell = ws.cell(header_row, next_col, 'FullAddress')
                cell.font = bold_font
                cell.alignment = center_align
            col_map['full_address'] = next_col
            next_col += 1

        if 'comment' not in col_map:
            if has_header:
                cell = ws.cell(header_row, next_col, 'comment')
                cell.font = bold_font
                cell.alignment = center_align
            col_map['comment'] = next_col
            next_col += 1

        col_map['start_row'] = start_row
        return col_map

    def process_file(self, input_filepath):
        if not os.path.exists(input_filepath):
            self.log(f"❌ Файл не найден: {input_filepath}")
            return False, None

        if input_filepath.lower().endswith('.xls'):
            self.log("❌ Формат .xls не поддерживается. Пожалуйста, сохраните файл в формате .xlsx.")
            return False, None

        base_dir, file_name = os.path.split(input_filepath)
        name_no_ext, ext = os.path.splitext(file_name)
        output_filepath = os.path.join(base_dir, f"{name_no_ext}_ПРОВЕРЕНО_OZON{ext}")

        self.log(f"📂 Загрузка Excel файла: {input_filepath}")
        wb = openpyxl.load_workbook(input_filepath)
        ws = wb.active

        col_map = self._detect_or_create_columns(ws)
        start_row = col_map['start_row']
        total_rows = ws.max_row

        col_ostr = col_map.get('ostrovok_link')
        col_mid = col_map.get('master_id')
        col_ozon = col_map['url_ozon']
        col_name = col_map['hotel_name']
        col_addr = col_map['full_address']
        col_comm = col_map['comment']

        data_row_indices = []
        for r_idx in range(start_row, total_rows + 1):
            has_mid = bool(col_mid and ws.cell(r_idx, col_mid).value is not None and str(ws.cell(r_idx, col_mid).value).strip())
            has_ostr = bool(col_ostr and (ws.cell(r_idx, col_ostr).value is not None or ws.cell(r_idx, col_ostr).hyperlink))
            if has_mid or has_ostr:
                data_row_indices.append(r_idx)

        total_data_rows = len(data_row_indices)
        self.log(f"📋 Раскладка: найдено {total_data_rows} строк для обработки (строки {start_row}..{total_rows}). Колонки: url_ozon={col_ozon}, hotel_name={col_name}, FullAddress={col_addr}, comment={col_comm}")

        if total_data_rows < 1:
            self.log("⚠ В файле нет строк данных.")
            return False, None

        self.log("🔍 Запуск браузерного движка сопоставления...")
        if not self.searcher.start():
            self.log("❌ Не удалось запустить Chromium/Playwright. Проверьте наличие Google Chrome.")
            return False, None

        gray_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
        blue_hyperlink_font = Font(name='Calibri', size=11, color="0000FF", underline="single")

        processed_cnt = 0
        matched_cnt = 0
        not_found_cnt = 0
        duplicate_cnt = 0
        seen_master_ids = set()
        review_items = []

        # Предварительно готовим метаданные строк и запускаем параллельную предзагрузку Островка (скользящее окно)
        row_meta = []
        prefetch_seen_mids = set()
        for row_idx in data_row_indices:
            current_mid = None
            if col_mid:
                val = ws.cell(row_idx, col_mid).value
                if val:
                    current_mid = str(val).strip()
            ostr_link = extract_cell_url(ws.cell(row_idx, col_ostr)) if col_ostr else None
            is_dup = bool(current_mid and current_mid in prefetch_seen_mids)
            if current_mid:
                prefetch_seen_mids.add(current_mid)
            row_meta.append((row_idx, current_mid, ostr_link, is_dup))

        PREFETCH_AHEAD = 8
        prefetch_executor = ThreadPoolExecutor(max_workers=4)
        prefetch_futures = {}

        def _schedule_prefetch(start_pos):
            scheduled = 0
            for j in range(start_pos, len(row_meta)):
                if scheduled >= PREFETCH_AHEAD:
                    break
                r_i, mid_j, link_j, dup_j = row_meta[j]
                if not dup_j and r_i not in prefetch_futures:
                    prefetch_futures[r_i] = prefetch_executor.submit(
                        self.ostrovok.fetch_hotel_data, url=link_j, mid=mid_j
                    )
                if not dup_j:
                    scheduled += 1

        empty_search_streak = 0
        try:
            self.log("🔎 Сканирование таблицы и сопоставление отелей (с параллельной предзагрузкой Островка x4)...")
            _schedule_prefetch(0)
            for idx_pos, (row_idx, current_mid, ostr_link, _) in enumerate(row_meta):
                self._wait_if_paused()
                if self.is_cancelled:
                    self.log("⏹ Обработка остановлена пользователем.")
                    break

                _schedule_prefetch(idx_pos + 1)

                if current_mid and current_mid in seen_master_ids:
                    ws.cell(row_idx, col_comm, "Копия")
                    for c in range(1, ws.max_column + 1):
                        ws.cell(row_idx, c).fill = gray_fill
                    duplicate_cnt += 1
                    processed_cnt += 1
                    self.log(f"[{processed_cnt}/{total_data_rows}] Строка {row_idx}: MID {current_mid} — ДУБЛИКАТ (Копия)")
                    self.progress_callback(processed_cnt, total_data_rows, f"Дубликат: MID {current_mid}")
                    continue

                if current_mid:
                    seen_master_ids.add(current_mid)

                fut = prefetch_futures.pop(row_idx, None)
                ostr_data = fut.result() if fut is not None else self.ostrovok.fetch_hotel_data(url=ostr_link, mid=current_mid)
                if not ostr_data or not ostr_data.get('name'):
                    self.log(f"[{processed_cnt+1}/{total_data_rows}] Строка {row_idx}: MID {current_mid or '---'} — Ошибка загрузки данных Островка")
                    ws.cell(row_idx, col_comm, "Ошибка загрузки Ostrovok")
                    not_found_cnt += 1
                    processed_cnt += 1
                    self.progress_callback(processed_cnt, total_data_rows, f"Нет данных: {current_mid}")
                    continue

                o_name = ostr_data['name']
                o_city = ostr_data.get('city', '')
                o_addr = ostr_data.get('address', '')

                self.log(f"[{processed_cnt+1}/{total_data_rows}] Строка {row_idx}: Островок: '{o_name}' ({o_city or o_addr})")

                if processed_cnt > 0 and processed_cnt % 15 == 0:
                    self.log("⏳ Короткая передышка 12с для защиты от лимитов поисковика...")
                    for _ in range(12):
                        if self.is_cancelled:
                            break
                        time.sleep(1.0)

                # Повтор строки при паузе из-за блокировки Ozon
                while not self.is_cancelled:
                    self._wait_if_paused()
                    if self.is_cancelled:
                        break
                    try:
                        candidates = self.searcher.search_candidates(o_name, city=o_city, address=o_addr)

                        def _cand_pre_score(c):
                            s_name = compare_names(o_name, c.get('name', ''))
                            cand_text = normalize_text(c.get('location', '') + ' ' + c.get('snippet', '') + ' ' + c.get('url', ''))
                            s_loc = 0.2 if (o_city and normalize_text(o_city) in cand_text) else 0.0
                            s_addr = 0.0
                            if o_addr:
                                addr_tokens = [w for w in normalize_text(o_addr).split() if len(w) >= 4 or w.isdigit()]
                                if addr_tokens:
                                    hits = sum(1 for w in addr_tokens if transliterate(w) in cand_text or w in cand_text)
                                    s_addr = 0.6 * (hits / len(addr_tokens))
                            return s_name + s_loc + s_addr

                        candidates_sorted = sorted(candidates, key=_cand_pre_score, reverse=True)[:4]

                        best_match = None
                        best_score = 0.0
                        best_details = None
                        best_reason = ""
                        evaluated_cands = []

                        for cand in candidates_sorted:
                            is_match, score, details, reason = self.matcher.evaluate_match(ostr_data, cand)
                            if details and not details.get('is_404') and (is_match or score >= 0.60):
                                h_s = extract_house_numbers(o_addr or o_name)
                                h_c = extract_house_numbers(details.get('address') or details.get('name') or '')
                                addr_ok = not (h_s and h_c and not (set(h_s) & set(h_c)))
                                if addr_ok and o_addr and details.get('address') and compare_addresses(o_addr, details['address']) < 0.30:
                                    addr_ok = False
                                if addr_ok:
                                    evaluated_cands.append({
                                        'url': details.get('url') or cand.get('url', ''),
                                        'name': details.get('name') or cand.get('name', ''),
                                        'address': details.get('address') or cand.get('location', ''),
                                        'images': (details.get('images') or [])[:6],
                                        'score': round(float(score or 0.0), 3),
                                        'reason': reason or '',
                                    })
                            if is_match and score > best_score:
                                best_match = cand
                                best_score = score
                                best_details = details
                                best_reason = reason
                                if score >= 0.85:
                                    break
                        if not best_match:
                            seen_u = {c.get('url') for c in candidates}
                            oz_full_cands = self.searcher.search_ozon_fullname(o_name, city=o_city, address=o_addr, seen=seen_u)
                            if oz_full_cands:
                                for cand in oz_full_cands:
                                    is_match, score, details, reason = self.matcher.evaluate_match(ostr_data, cand)
                                    if details and not details.get('is_404') and (is_match or score >= 0.60):
                                        h_s = extract_house_numbers(o_addr or o_name)
                                        h_c = extract_house_numbers(details.get('address') or details.get('name') or '')
                                        addr_ok = not (h_s and h_c and not (set(h_s) & set(h_c)))
                                        if addr_ok and o_addr and details.get('address') and compare_addresses(o_addr, details['address']) < 0.30:
                                            addr_ok = False
                                        if addr_ok:
                                            evaluated_cands.append({
                                                'url': details.get('url') or cand.get('url', ''),
                                                'name': details.get('name') or cand.get('name', ''),
                                                'address': details.get('address') or cand.get('location', ''),
                                                'images': (details.get('images') or [])[:6],
                                                'score': round(float(score or 0.0), 3),
                                                'reason': reason or '',
                                            })
                                    if is_match and score > best_score:
                                        best_match = cand
                                        best_score = score
                                        best_details = details
                                        best_reason = reason
                                        if score >= 0.85:
                                            break
                        if not candidates and not best_match:
                            empty_search_streak += 1
                            if empty_search_streak >= 3:
                                empty_search_streak = 0
                                self.log("⏳ 3 строки подряд без выдачи поисковика — пауза 35с и повтор строки...")
                                for _ in range(35):
                                    if self.is_cancelled:
                                        break
                                    time.sleep(1.0)
                                if not self.is_cancelled:
                                    continue
                        else:
                            empty_search_streak = 0
                        break
                    except OzonBlockedError as block_err:
                        self._save_workbook_atomic(wb, output_filepath)
                        self.log(f"💾 Промежуточный прогресс сохранён перед паузой: {output_filepath}")
                        self.pause(str(block_err))

                if self.is_cancelled:
                    self.log("⏹ Обработка остановлена пользователем.")
                    break

                if best_match and best_details:
                    matched_cnt += 1
                    target_url = best_details['url']
                    hotel_title = _sanitize_excel_text(best_details.get('name') or o_name)
                    full_address = _sanitize_excel_text(best_details.get('address') or f"{o_addr}, {o_city}".strip(', '))

                    cell_ozon = ws.cell(row_idx, col_ozon)
                    cell_ozon.value = target_url
                    cell_ozon.hyperlink = target_url
                    cell_ozon.font = blue_hyperlink_font

                    ws.cell(row_idx, col_name, hotel_title)
                    ws.cell(row_idx, col_addr, full_address)
                    ws.cell(row_idx, col_comm, "")

                    self.log(f"  ✅ МАТЧ: '{hotel_title}' | Адрес: {full_address} | {best_reason}")
                else:
                    not_found_cnt += 1
                    ws.cell(row_idx, col_comm, "Нет на Ozon")
                    self.log(f"  ❌ Не найден на Ozon Travel")

                if not (best_match and best_details) or best_score < 0.78:
                    review_items.append({
                        'row_idx': row_idx,
                        'mid': current_mid or '',
                        'status': 'uncertain' if (best_match and best_details) else 'not_found',
                        'reason': best_reason if (best_match and best_details) else 'Не найден автоматически',
                        'ostrovok_url': ostr_link or (f"https://ostrovok.ru/hotel/russia/moscow/mid{current_mid}/" if current_mid else ''),
                        'ostrovok_name': o_name,
                        'ostrovok_city': o_city,
                        'ostrovok_address': o_addr,
                        'ostrovok_images': (ostr_data.get('images') or [])[:6],
                        'current_ozon_url': best_details['url'] if (best_match and best_details) else '',
                        'current_ozon_name': (best_details.get('name') or '') if (best_match and best_details) else '',
                        'current_ozon_address': (best_details.get('address') or '') if (best_match and best_details) else '',
                        'candidates': sorted(evaluated_cands, key=lambda x: x.get('score', 0), reverse=True)[:4],
                        'decision': 'pending',
                    })

                processed_cnt += 1
                self.progress_callback(processed_cnt, total_data_rows, f"Обработано {processed_cnt}/{total_data_rows}")

                if processed_cnt % 10 == 0:
                    self._save_workbook_atomic(wb, output_filepath)

            if self._save_workbook_atomic(wb, output_filepath):
                self.log(f"💾 Результат успешно сохранен: {output_filepath}")
            try:
                from review_ozon import save_review_data
                if review_items:
                    save_review_data(output_filepath, review_items)
                    self.log(f"🔍 Для быстрой перепроверки в Chrome подготовлено строк: {len(review_items)}")
            except Exception as rev_err:
                logger.debug(f"Review data save skipped: {rev_err}")
            self.log(f"📊 ИТОГИ: Всего={processed_cnt}, Совпадений={matched_cnt}, Нет на Ozon={not_found_cnt}, Копий={duplicate_cnt}")
            return True, output_filepath
        finally:
            prefetch_executor.shutdown(wait=False, cancel_futures=True)
            self.searcher.close()
            self.ostrovok.close()
            self.matcher.close()
