# ================================================================
# МАССОВЫЙ ПОИСК И ОТБОР НАУЧНЫХ СТАТЕЙ
# ================================================================
#
# ЧТО ДЕЛАЕТ ПРОГРАММА:
#
# 1. Находит все Excel-файлы в указанной папке по заданному шаблону.
# 2. Обрабатывает каждый файл отдельно.
# 3. Удаляет публикации, язык оригинала которых не русский
#    и не английский.
# 4. Ищет публикации по названию, авторам и году.
# 5. Получает DOI и библиографические данные.
# 6. Ищет оригинальную аннотацию статьи.
# 7. Сравнивает аннотацию с Текст_Реферата.
# 8. Выявляет точные совпадения и вероятные переводы.
# 9. Оставляет статьи с самостоятельными рефератами.
# 10. Ищет окончательную опубликованную версию статьи.
# 11. Скачивает доступные издательские PDF.
# 12. Создаёт отдельные Excel-отчёты для каждого файла.
#
# ИСХОДНЫЕ ФАЙЛЫ НЕ ИЗМЕНЯЮТСЯ.
#
# ================================================================


# =========================
# БЛОК 1. ИМПОРТ БИБЛИОТЕК
# =========================

import os
import re
import time
import hashlib
import logging
import unicodedata
from pathlib import Path
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from difflib import SequenceMatcher
from functools import lru_cache
from urllib.parse import quote, urljoin, urlsplit

import requests
import pandas as pd
import fitz

from bs4 import BeautifulSoup
from rapidfuzz import fuzz
from tqdm import tqdm

# =========================
# БЛОК 2. НАСТРОЙКИ
# =========================

# ------------------------------------------------
# ПУТЬ К ПАПКЕ С ИСХОДНЫМИ EXCEL-ФАЙЛАМИ
# ------------------------------------------------

INPUT_FOLDER = Path(r"C:\Users\askuser\Desktop\mat\summary\reports_29\excel\decode")

# ------------------------------------------------
# ПУТЬ К ПАПКЕ С РЕЗУЛЬТАТАМИ
# ------------------------------------------------

OUTPUT_FOLDER = Path(r"C:\Users\askuser\Desktop\mat\summary\reports_29\excel\decode\Articles_Results")

# ------------------------------------------------
# ШАБЛОН НАЗВАНИЙ ФАЙЛОВ
#
# Например:
# "*.xlsx"           — все Excel-файлы
# "articles_*.xlsx"  — только файлы articles_...
# "2026_*.xlsx"      — только файлы 2026_...
#
# ЗАПОЛНИ НУЖНЫЙ ТЕБЕ ПАТТЕРН
# ------------------------------------------------

FILE_PATTERN = "*.xlsx"

# ------------------------------------------------
# EMAIL ДЛЯ UNPAYWALL
#
# Unpaywall требует адрес электронной почты
# для работы своего API.
# Укажи свой email.
# ------------------------------------------------

UNPAYWALL_EMAIL = os.getenv("UNPAYWALL_EMAIL", "").strip()
OPENALEX_API_KEY = os.getenv("OPENALEX_API_KEY", "").strip()

# ------------------------------------------------
# МОДЕЛЬ ДЛЯ МНОГОЯЗЫЧНОГО СРАВНЕНИЯ ТЕКСТОВ
#
# Поддерживает русский и английский.
# При первом запуске скачивается автоматически.
# ------------------------------------------------

MODEL_NAME = "sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2"

# ------------------------------------------------
# ПОРОГИ СХОДСТВА
#
# Важно:
# Семантическое сходство само по себе не доказывает,
# что один текст является дословным переводом другого.
#
# Поэтому используем консервативные пороги.
# ------------------------------------------------

TRANSLATION_THRESHOLD = 0.94

REVIEW_THRESHOLD = 0.82

# ------------------------------------------------
# ДОПУСК ПО ГОДУ ПУБЛИКАЦИИ
# ------------------------------------------------

YEAR_TOLERANCE = 1
RELIABLE_MATCH_SCORE = 88

# ------------------------------------------------
# ПАУЗЫ МЕЖДУ ЗАПРОСАМИ
# ------------------------------------------------

REQUEST_DELAY = 0.15

# ------------------------------------------------
# ОГРАНИЧЕНИЕ НА КОЛИЧЕСТВО СТРАНИЦ PDF,
# КОТОРЫЕ БУДУТ ИЗВЛЕКАТЬСЯ ДЛЯ ПОИСКА АННОТАЦИИ
# ------------------------------------------------

PDF_PAGES_TO_CHECK = 4

# ------------------------------------------------
# СКАЧИВАТЬ ТОЛЬКО ИЗДАТЕЛЬСКИЕ PDF
# ------------------------------------------------

ONLY_PUBLISHED_VERSION = True

# ------------------------------------------------
# ОБЯЗАТЕЛЬНЫЕ КОЛОНКИ EXCEL
# ------------------------------------------------

REQUIRED_COLUMNS = [
    "ID",
    "Рубрика",
    "Авторы",
    "Название_Статьи",
    "Ключевые_слова",
    "Текст_Реферата",
    "Год_реф",
    "Язык"
]


# =========================
# БЛОК 3. НАСТРОЙКА ЛОГОВ
# =========================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(
            "article_processor.log",
            encoding="utf-8"
        ),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)


# =========================
# БЛОК 4. HTTP-СЕССИЯ
# =========================

session = requests.Session()

session.headers.update({
    "User-Agent": "ScientificArticleProcessor/1.0",
    "Accept": "application/json, application/pdf, text/html"
})

openalex_retry_after = 0.0


class OpenAlexUnavailable(Exception):
    """Поиск временно ограничен или недоступен."""


def retry_delay(header):
    try:
        return max(1, int(header))
    except (TypeError, ValueError):
        if header:
            try:
                date = parsedate_to_datetime(header)
                return max(1, (date - datetime.now(timezone.utc)).total_seconds())
            except (TypeError, ValueError, OverflowError):
                pass
        return 60


def request_get(url, params=None, timeout=30):

    """
    Универсальная функция HTTP-запроса.

    При ошибке возвращает None.
    """

    global openalex_retry_after
    is_openalex = urlsplit(url).hostname == "api.openalex.org"
    if is_openalex:
        if time.monotonic() < openalex_retry_after:
            raise OpenAlexUnavailable("OpenAlex ограничил запросы")
        if OPENALEX_API_KEY:
            params = {**(params or {}), "api_key": OPENALEX_API_KEY}

    try:

        response = session.get(
            url,
            params=params,
            timeout=timeout
        )

        if response.status_code == 200:
            return response

        if is_openalex and response.status_code in {401, 403, 429}:
            delay = retry_delay(response.headers.get("Retry-After"))
            openalex_retry_after = time.monotonic() + delay
            logger.warning("HTTP %s: %s", response.status_code, url)
            raise OpenAlexUnavailable("OpenAlex ограничил запросы")
        if is_openalex and response.status_code >= 500:
            raise OpenAlexUnavailable("OpenAlex временно недоступен")

        logger.warning(
            f"HTTP {response.status_code}: {url}"
        )

    except requests.RequestException as error:

        if is_openalex:
            raise OpenAlexUnavailable("Ошибка соединения с OpenAlex") from None
        logger.warning(
            f"Ошибка запроса {url}: {error}"
        )

    return None


# =========================
# БЛОК 5. ЗАГРУЗКА МОДЕЛИ
# =========================

@lru_cache(maxsize=1)
def get_model():
    from sentence_transformers import SentenceTransformer

    logger.info("Загрузка модели сравнения текстов...")
    model = SentenceTransformer(MODEL_NAME)
    logger.info("Модель загружена.")
    return model


# =========================
# БЛОК 6. НОРМАЛИЗАЦИЯ ТЕКСТОВ
# =========================

def normalize_text(text):

    """
    Приведение текста к единому формату.

    Убираем:
    - HTML-теги;
    - лишние пробелы;
    - различия в регистре;
    - лишнюю пунктуацию;
    - некоторые различия Unicode.

    Это необходимо для поиска дословных совпадений.
    """

    if pd.isna(text):
        return ""

    text = str(text)

    text = BeautifulSoup(
        text,
        "html.parser"
    ).get_text(" ")

    text = unicodedata.normalize(
        "NFKC",
        text
    )

    text = text.lower()

    text = re.sub(
        r"https?://\S+",
        " ",
        text
    )

    text = re.sub(
        r"[^\w\s]",
        " ",
        text,
        flags=re.UNICODE
    )

    text = re.sub(
        r"\s+",
        " ",
        text
    )

    return text.strip()


def normalize_title(title):

    """
    Нормализация названия публикации.
    """

    return normalize_text(title)


def text_hash(text):

    """
    Контрольная сумма текста.
    """

    return hashlib.sha256(
        normalize_text(text).encode("utf-8")
    ).hexdigest()


# =========================
# БЛОК 7. ОПРЕДЕЛЕНИЕ ЯЗЫКА ОРИГИНАЛА
# =========================

def normalize_language(value):

    """
    Определяем язык по колонке Язык.

    ВНИМАНИЕ:
    Здесь НЕ определяется язык реферата.

    Используется исключительно значение колонки Язык,
    которое характеризует язык оригинальной публикации.
    """

    if pd.isna(value):
        return "OTHER"

    languages = {
        part.strip().rstrip(".")
        for part in re.split(r"[/\\,;]+", str(value).casefold())
    }
    if languages & {"русский", "рус", "ru", "russian", "rus"}:
        return "RU"
    if languages & {"английский", "англ", "en", "english", "eng"}:
        return "EN"
    return "OTHER"


# =========================
# БЛОК 8. ПОИСК ЧЕРЕЗ CROSSREF
# =========================

def search_crossref(title, authors, year, *, query_authors=True):

    """
    Поиск статьи через Crossref.

    Crossref используется для получения:
    - DOI;
    - названия;
    - авторов;
    - года;
    - аннотации;
    - издателя.

    Возвращается наиболее подходящий результат.
    """

    url = "https://api.crossref.org/works"

    params = {
        "query.title": title,
        "rows": 10,
        "select": "DOI,title,author,published,issued,published-print,published-online,abstract,publisher,type,URL,link"
    }
    if authors and query_authors:
        params["query.author"] = authors

    response = request_get(
        url,
        params=params
    )

    if response is None:
        return None

    try:

        items = response.json()["message"]["items"]

    except (ValueError, KeyError):
        return None

    target_title = normalize_title(title)

    best_item = None
    best_score = 0

    for item in items:

        titles = item.get("title", [])

        if not titles:
            continue

        candidate_title = normalize_title(
            titles[0]
        )

        title_score = fuzz.ratio(
            target_title,
            candidate_title
        )

        total_score = bibliographic_score(
            title_score, authors, item.get("author", []),
            year, get_publication_year(item),
        )

        if total_score > best_score:

            best_score = total_score
            best_item = item

    if best_score < RELIABLE_MATCH_SCORE and authors and query_authors:
        alternative = search_crossref(title, authors, year, query_authors=False)
        if alternative and alternative["_match_score"] > best_score:
            return alternative

    if best_item is None or best_score < 82:
        return None

    best_item["_match_score"] = best_score

    return best_item


# =========================
# БЛОК 9. ВСПОМОГАТЕЛЬНЫЕ
# ФУНКЦИИ БИБЛИОГРАФИИ
# =========================

def get_publication_year(item):

    """
    Получение года публикации Crossref.
    """

    possible_fields = [
        "published-print",
        "published-online",
        "published",
        "issued"
    ]

    for field in possible_fields:

        date = item.get(field, {})

        parts = date.get(
            "date-parts",
            []
        )

        if parts and parts[0]:

            return parts[0][0]

    return None


def compare_authors(source_authors, crossref_authors):

    """
    Сравнение авторов из Excel с Crossref.
    """

    if not source_authors or not crossref_authors:
        return 50

    source = normalize_text(source_authors)

    candidates = []

    for author in crossref_authors:

        name = (
            str(author.get("given", ""))
            + " "
            + str(author.get("family", ""))
        )

        candidates.append(
            normalize_text(name)
        )

    target = " ".join(candidates)

    if not target:
        return 50

    return fuzz.token_set_ratio(
        source,
        target
    )


def bibliographic_score(title_score, authors, candidate_authors, year, candidate_year):
    if title_score < 85:
        return 0
    score = title_score
    if authors and candidate_authors:
        source_words = set(normalize_text(authors).split())
        surnames = {
            normalize_text(author.get("family", ""))
            for author in candidate_authors
        } - {""}
        if source_words & surnames:
            author_score = 100
        else:
            author_score = compare_authors(authors, candidate_authors)
            if author_score < 65:
                return min(score, 87)
        score = 0.8 * score + 0.2 * author_score
    if year and candidate_year and abs(year - candidate_year) > YEAR_TOLERANCE:
        score -= 7
    return score


def get_crossref_abstract(item):

    """
    Получение аннотации Crossref.

    Crossref иногда содержит HTML-разметку.
    """

    abstract = item.get(
        "abstract",
        ""
    )

    if not abstract:
        return ""

    return BeautifulSoup(
        abstract,
        "html.parser"
    ).get_text(" ", strip=True)


# =========================
# БЛОК 10. ПОИСК ЧЕРЕЗ OPENALEX
# =========================

def search_openalex(title, authors, year):

    """
    Дополнительный поиск публикации через OpenAlex.

    Нужен для:
    - уточнения DOI;
    - получения аннотации;
    - поиска издательских версий;
    - получения ссылок на PDF.
    """

    url = "https://api.openalex.org/works"

    params = {
        "search": title,
        "per-page": 10
    }

    response = request_get(
        url,
        params=params
    )

    if response is None:
        return None

    try:

        results = response.json()["results"]

    except (ValueError, KeyError):
        return None

    target = normalize_title(title)

    best = None
    best_score = 0

    for item in results:

        candidate = normalize_title(
            item.get("title", "")
        )

        candidate_authors = [
            {"given": " ".join(parts[:-1]), "family": parts[-1]}
            for authorship in item.get("authorships", [])
            if (parts := (authorship.get("author", {}).get("display_name") or "").split())
        ]
        score = bibliographic_score(
            fuzz.ratio(target, candidate), authors, candidate_authors,
            year, item.get("publication_year"),
        )

        if score > best_score:

            best_score = score
            best = item

    if best is None or best_score < 82:
        return None

    best["_match_score"] = best_score

    return best


def decode_openalex_abstract(item):

    """
    OpenAlex хранит аннотации в формате
    inverted index.

    Восстанавливаем первоначальный порядок слов.
    """

    inverted = item.get(
        "abstract_inverted_index"
    )

    if not inverted:
        return ""

    words = {}

    for word, positions in inverted.items():

        for position in positions:
            words[position] = word

    if not words:
        return ""

    return " ".join(
        words[index]
        for index in sorted(words)
    )


# =========================
# БЛОК 11. ПОЛУЧЕНИЕ DOI
# =========================

def find_article(title, authors, year):

    """
    Сначала ищем публикацию в Crossref,
    затем при необходимости в OpenAlex.

    Crossref и OpenAlex могут вернуть разные
    библиографические данные, поэтому сохраняем
    результаты обоих поисков.
    """

    crossref = search_crossref(
        title,
        authors,
        year
    )

    time.sleep(REQUEST_DELAY)

    openalex = None
    search_error = ""
    try:
        if crossref and crossref["_match_score"] >= RELIABLE_MATCH_SCORE and crossref.get("DOI"):
            doi_url = "https://doi.org/" + quote(crossref["DOI"], safe="/")
            response = request_get("https://api.openalex.org/works/" + doi_url)
            if response is not None:
                try:
                    openalex = response.json()
                except ValueError:
                    pass
        if not openalex:
            openalex = search_openalex(title, authors, year)
    except OpenAlexUnavailable as error:
        search_error = str(error)
    if (
        crossref and crossref["_match_score"] < RELIABLE_MATCH_SCORE
        and openalex and openalex.get("_match_score", 0) >= RELIABLE_MATCH_SCORE
    ):
        crossref = None

    time.sleep(REQUEST_DELAY)

    result = {
        "crossref": crossref,
        "openalex": openalex,
        "doi": "",
        "abstract": "",
        "alternate_abstract": "",
        "title_found": "",
        "publisher": "",
        "match_score": 0,
        "search_error": search_error,
    }

    if crossref:

        result["doi"] = crossref.get(
            "DOI",
            ""
        )

        result["abstract"] = get_crossref_abstract(
            crossref
        )

        titles = crossref.get("title", [])

        if titles:
            result["title_found"] = titles[0]

        result["publisher"] = crossref.get(
            "publisher",
            ""
        )

        result["match_score"] = crossref.get(
            "_match_score",
            0
        )

    openalex_doi = (
        (openalex.get("doi") or "").removeprefix("https://doi.org/")
        if openalex else ""
    )

    if crossref and openalex and (
        not openalex_doi or openalex_doi.casefold() != result["doi"].casefold()
    ):
        result["openalex"] = None
        return result

    if openalex and (
        not crossref
        or (openalex_doi and openalex_doi.casefold() == result["doi"].casefold())
    ):

        if not result["doi"]:

            result["doi"] = openalex_doi

        openalex_abstract = decode_openalex_abstract(openalex)
        if not result["abstract"]:
            result["abstract"] = openalex_abstract
        elif normalize_text(openalex_abstract) != normalize_text(result["abstract"]):
            result["alternate_abstract"] = openalex_abstract

        if not result["title_found"]:

            result["title_found"] = openalex.get(
                "title",
                ""
            )

        result["openalex_match_score"] = openalex.get(
            "_match_score",
            0
        )

    return result


# =========================
# БЛОК 12. ПОИСК ИЗДАТЕЛЬСКОГО PDF
# =========================

def publisher_page(doi):
    if not doi:
        return None, None
    response = request_get("https://doi.org/" + quote(doi, safe="/"))
    if response is None:
        return None, None
    content_type = response.headers.get("Content-Type", "").lower()
    if "text/html" in content_type:
        page = BeautifulSoup(response.content, "html.parser")
        doi_tag = page.find("meta", attrs={"name": re.compile(r"^citation_doi$", re.I)})
        if doi_tag:
            page_doi = doi_tag.get("content", "").strip().casefold().removeprefix("https://doi.org/")
            if page_doi and page_doi != doi.casefold():
                return None, None
        return response, page
    return response, None


def publisher_pdf_urls(response, page):
    if response is None:
        return
    if response.content.startswith(b"%PDF-"):
        yield response.url
    elif page is not None:
        for tag in page.find_all("meta", attrs={"name": re.compile(r"^citation_pdf_url$", re.I)}):
            if content := tag.get("content", "").strip():
                yield urljoin(response.url, content)


def find_published_pdf(doi, openalex_item, crossref=None, response=None, page=None):

    """
    Ищем только окончательную опубликованную версию.

    Источники:
    1. Unpaywall.
    2. OpenAlex locations.
    3. Ссылки Crossref для версии публикации.
    4. Страница журнала, на которую ведёт DOI.

    Не скачиваем accepted manuscript
    и submitted manuscript.
    """

    candidates = []

    # ------------------------------------------------
    # 1. UNPAYWALL
    # ------------------------------------------------

    if doi and UNPAYWALL_EMAIL:

        url = (
            "https://api.unpaywall.org/v2/"
            + doi
        )

        unpaywall_response = request_get(
            url,
            params={
                "email": UNPAYWALL_EMAIL
            }
        )

        if unpaywall_response:

            try:

                data = unpaywall_response.json()

                locations = data.get(
                    "oa_locations",
                    []
                )

                for location in locations:

                    version = location.get(
                        "version"
                    )

                    pdf_url = location.get(
                        "url_for_pdf"
                    )

                    host = location.get(
                        "host_type"
                    )

                    # Принимаем только publishedVersion
                    # и размещение у издателя.

                    if (
                        version == "publishedVersion"
                        and host == "publisher"
                        and pdf_url
                    ):

                        candidates.append({
                            "url": pdf_url,
                            "source": "Unpaywall",
                            "version": version
                        })

            except (ValueError, KeyError):
                pass

        time.sleep(REQUEST_DELAY)

    # ------------------------------------------------
    # 2. OPENALEX
    # ------------------------------------------------

    if openalex_item:

        locations = openalex_item.get(
            "locations",
            []
        )

        for location in locations:

            source = location.get(
                "source"
            ) or {}

            version = location.get(
                "version"
            )

            pdf_url = location.get(
                "pdf_url"
            )

            source_type = source.get(
                "type"
            )

            # Тип площадки в OpenAlex отличается от версии статьи.
            if (
                version == "publishedVersion"
                and pdf_url
                and source_type in {"journal", "conference", "ebook platform", "book series"}
            ):

                candidates.append({
                    "url": pdf_url,
                    "source": "OpenAlex",
                    "version": version
                })

    for link in (crossref or {}).get("link", []):
        if link.get("content-type") == "application/pdf" and link.get("content-version") == "vor":
            candidates.append({"url": link.get("URL", ""), "source": "Crossref"})

    seen = set()
    for candidate in candidates:
        url = candidate["url"]
        if urlsplit(url).scheme in {"https", "http"} and url not in seen:
            seen.add(url)
            yield candidate

    for url in publisher_pdf_urls(response, page):
        if urlsplit(url).scheme in {"https", "http"} and url not in seen:
            seen.add(url)
            yield {
                "url": url,
                "source": "Страница издателя",
                "content": response.content if response.content.startswith(b"%PDF-") else None,
            }


# =========================
# БЛОК 13. СКАЧИВАНИЕ PDF
# =========================

def fetch_pdf(url):
    """Получаем PDF в память для проверки аннотации."""
    try:
        with session.get(url, timeout=60) as response:
            if response.status_code == 200 and response.content.startswith(b"%PDF-"):
                return response.content
    except requests.RequestException as error:
        logger.warning(f"Ошибка загрузки PDF: {error}")

    return None


# =========================
# БЛОК 14. ИЗВЛЕЧЕНИЕ АННОТАЦИИ ИЗ PDF
# =========================

ABSTRACT_LABEL = r"(?:graphical[ \t]+abstract|structured[ \t]+abstract|abstract|аннотация|реферат)"
ABSTRACT_SECTION = re.compile(
    rf"^[ \t]*(?:\d+[.)][ \t]+)?(?P<label>{ABSTRACT_LABEL})\b"
    r"(?:[ \t]*[:.\-–—−][ \t]*|[ \t]+|[ \t]*(?=\n))",
    re.IGNORECASE | re.MULTILINE,
)
ABSTRACT_END = re.compile(
    r"^[ \t]*(?:\d+(?:\.\d+)*[.)]?[ \t]+)?"
    r"(?:key[ \t-]*words?|index[ \t]+terms|ключевые[ \t]+слова|"
    r"introduction|введение|references|литература|список[ \t]+литературы|"
    r"highlights|abbreviations|сокращения)\b"
    r"|[ \t]+(?:key[ \t-]*words?|index[ \t]+terms|ключевые[ \t]+слова)"
    r"[ \t]*[:.\-–—−]",
    re.IGNORECASE | re.MULTILINE,
)
ABSTRACT_NUMBERED_SECTION = re.compile(
    r"^[ \t]*[12][.)][ \t]+"
    r"(?:background|materials[ \t]+and[ \t]+methods|methods|methodology|"
    r"results|discussion|theory|experimental[ \t]+(?:setup|procedure)|"
    r"материалы[ \t]+и[ \t]+методы|методы|результаты|обсуждение)\b",
    re.IGNORECASE | re.MULTILINE,
)


def abstracts_from_pdf_text(text):
    text = unicodedata.normalize("NFKC", text).replace("\u00ad", "")
    headings = list(ABSTRACT_SECTION.finditer(text))
    abstracts = []
    for index, heading in enumerate(headings):
        if heading["label"].casefold().startswith("graphical"):
            continue

        next_heading = headings[index + 1] if index + 1 < len(headings) else None
        section_end = next_heading.start() if next_heading else len(text)
        boundary = ABSTRACT_END.search(text, heading.end(), section_end)
        if boundary is None:
            boundary = ABSTRACT_NUMBERED_SECTION.search(text, heading.end(), section_end)
        if boundary is None and next_heading is None:
            continue

        end = boundary.start() if boundary else section_end
        abstract = text[heading.end():end]
        abstract = re.sub(r"(?<=\w)-[ \t]*\n[ \t]*(?=\w)", "", abstract)
        abstract = " ".join(abstract.split()).strip(" :.—–-")
        if 35 <= len(abstract) <= 5000 and len(abstract.split()) >= 7:
            abstracts.append(abstract)
    return list(dict.fromkeys(abstracts))


def extract_abstracts_from_pdf(pdf_content):
    """Ищем аннотации в порядке PDF и, при необходимости, по координатам."""
    try:
        with fitz.open(stream=pdf_content, filetype="pdf") as document:
            page_count = min(PDF_PAGES_TO_CHECK, len(document))
            for sort in (False, True):
                text = "\n".join(
                    document[index].get_text(sort=sort)
                    for index in range(page_count)
                )
                abstracts = abstracts_from_pdf_text(text)
                if abstracts:
                    return abstracts
    except (RuntimeError, ValueError) as error:
        logger.warning(f"Ошибка чтения PDF: {error}")
    return []


# =========================
# БЛОК 15. СРАВНЕНИЕ АННОТАЦИЙ
# =========================

def split_sentences(text):

    """
    Разделение текста на предложения.

    Нужно для проверки того, насколько
    предложения одного текста соответствуют
    предложениям другого.
    """

    text = re.sub(
        r"\s+",
        " ",
        str(text)
    )

    sentences = re.split(
        r"(?<=[.!?])\s+",
        text
    )

    return [
        sentence.strip()
        for sentence in sentences
        if len(sentence.strip()) > 20
    ]


def semantic_similarity(text1, text2):

    """
    Межъязыковое семантическое сравнение.

    Модель поддерживает русский и английский.

    Важно:
    Семантическое сходство показывает близость
    содержания, но не является доказательством
    дословного перевода.

    Поэтому результат используется совместно
    с проверкой предложений.
    """

    if not text1 or not text2:
        return 0.0

    from sentence_transformers import util

    embeddings = get_model().encode(
        [text1, text2],
        convert_to_tensor=True,
        normalize_embeddings=True
    )

    score = util.cos_sim(
        embeddings[0],
        embeddings[1]
    ).item()

    return float(score)


def sentence_alignment(text1, text2):

    """
    Проверяем соответствие отдельных предложений.

    Для каждого предложения первого текста
    ищем наиболее похожее предложение второго.

    Затем считаем долю предложений,
    имеющих достаточно близкое соответствие.

    Это помогает отличать полный перевод
    от простого тематического сходства.
    """

    sentences1 = split_sentences(text1)
    sentences2 = split_sentences(text2)

    if not sentences1 or not sentences2:
        return 0.0

    from sentence_transformers import util

    model = get_model()
    embeddings1 = model.encode(
        sentences1,
        convert_to_tensor=True,
        normalize_embeddings=True
    )

    embeddings2 = model.encode(
        sentences2,
        convert_to_tensor=True,
        normalize_embeddings=True
    )

    similarity_matrix = util.cos_sim(
        embeddings1,
        embeddings2
    )

    # Для каждого предложения первого текста
    # выбираем максимальное сходство.

    max_scores_1 = similarity_matrix.max(
        dim=1
    ).values

    # И аналогично в обратную сторону.

    max_scores_2 = similarity_matrix.max(
        dim=0
    ).values

    matched_1 = (
        max_scores_1 >= 0.88
    ).float().mean().item()

    matched_2 = (
        max_scores_2 >= 0.88
    ).float().mean().item()

    return min(
        matched_1,
        matched_2
    )


def compare_abstracts(reference, original_abstract):

    """
    Основная функция сравнения.

    Варианты:
    EXACT       — практически дословное совпадение;
    TRANSLATED  — вероятный дословный перевод;
    REVIEW      — неоднозначное совпадение;
    DIFFERENT   — тексты отличаются;
    NO_ABSTRACT — аннотация не найдена.

    Язык реферата не ограничивается.
    """

    normalized_abstract = normalize_text(original_abstract)
    normalized_reference = normalize_text(reference)

    if not normalized_abstract:

        return {
            "status": "NO_ABSTRACT",
            "similarity": None,
            "alignment": None
        }

    if not normalized_reference:

        return {
            "status": "REVIEW",
            "similarity": None,
            "alignment": None
        }

    # Сохраняем десятичные знаки и знак минуса при сравнении чисел.
    number_pattern = r"[-−+]?\d+(?:[.,]\d+)?%?"
    reference_numbers = sorted(
        number.replace(",", ".").replace("−", "-")
        for number in re.findall(number_pattern, reference)
    )
    abstract_numbers = sorted(
        number.replace(",", ".").replace("−", "-")
        for number in re.findall(number_pattern, original_abstract)
    )
    same_numbers = reference_numbers == abstract_numbers
    if normalized_reference == normalized_abstract:
        return {
            "status": "EXACT" if same_numbers else "REVIEW",
            "similarity": 1.0,
            "alignment": 1.0
        }

    # Межъязыковое сравнение.

    semantic_score = semantic_similarity(
        reference,
        original_abstract
    )

    alignment_score = sentence_alignment(
        reference,
        original_abstract
    )

    # Сначала проверяем вероятность полного перевода.

    if (
        same_numbers
        and semantic_score >= TRANSLATION_THRESHOLD
        and alignment_score == 1.0
        and bool(re.search(r"[а-яё]", normalized_reference))
        != bool(re.search(r"[а-яё]", normalized_abstract))
    ):

        return {
            "status": "TRANSLATED",
            "similarity": semantic_score,
            "alignment": alignment_score
        }

    # Частичное или неоднозначное совпадение.

    if (
        semantic_score >= REVIEW_THRESHOLD
        or alignment_score >= 0.50
        or SequenceMatcher(None, normalized_reference, normalized_abstract, autojunk=False).ratio() >= 0.90
    ):

        return {
            "status": "REVIEW",
            "similarity": semantic_score,
            "alignment": alignment_score
        }

    return {
        "status": "DIFFERENT",
        "similarity": semantic_score,
        "alignment": alignment_score
    }


# =========================
# БЛОК 16. ФОРМИРОВАНИЕ ИМЁН PDF
# =========================

def safe_filename(value):

    """
    Удаляем символы, запрещённые в именах файлов.
    """

    value = str(value)

    value = re.sub(
        r'[<>:"/\\|?*]',
        "_",
        value
    )

    value = re.sub(
        r"\s+",
        "_",
        value
    )

    return value[:120]


# =========================
# БЛОК 17. ОБРАБОТКА ОДНОЙ СТАТЬИ
# =========================

EMPTY_RESULT = {
    "DOI": "",
    "Найденное_название": "",
    "Издатель": "",
    "Оригинальная_аннотация": "",
    "Сходство": None,
    "Соответствие_предложений": None,
    "Статус_сравнения": "",
    "Статус_поиска": "",
    "URL_публикации": "",
    "Источник_PDF": "",
    "PDF": "",
    "Решение": "",
    "Причина": ""
}


def cell_text(value):
    return "" if pd.isna(value) else str(value).strip()


def parse_year(value):
    try:
        year = float(cell_text(value))
    except ValueError:
        return None

    return int(year) if year.is_integer() and year > 0 else None


def process_article(row, pdf_folder):

    """
    Обработка одной записи Excel.

    Возвращает:
    - решение по статье;
    - библиографические сведения;
    - результаты сравнения;
    - путь к скачанному PDF.
    """

    title = cell_text(row.get("Название_Статьи"))
    authors = cell_text(row.get("Авторы"))
    reference = cell_text(row.get("Текст_Реферата"))
    year = parse_year(row.get("Год_реф"))
    language = normalize_language(row.get("Язык"))
    result = EMPTY_RESULT.copy()

    # --------------------------------------------
    # 1. ФИЛЬТРАЦИЯ ПО ЯЗЫКУ ОРИГИНАЛА
    # --------------------------------------------

    if language == "OTHER":

        result["Решение"] = "DELETE"

        result["Причина"] = (
            "Язык оригинальной публикации "
            "не русский и не английский"
        )

        result["Статус_поиска"] = "NOT_SEARCHED"

        return result

    # --------------------------------------------
    # 2. ПРОВЕРКА НАЛИЧИЯ НАЗВАНИЯ
    # --------------------------------------------

    if not title:

        result["Решение"] = "REVIEW"

        result["Причина"] = (
            "Отсутствует название статьи"
        )

        return result

    # --------------------------------------------
    # 3. ПОИСК ПУБЛИКАЦИИ
    # --------------------------------------------

    found = find_article(
        title,
        authors,
        year
    )

    crossref = found["crossref"]
    openalex = found["openalex"]

    if not crossref and not openalex:

        result["Решение"] = "REVIEW"

        result["Статус_поиска"] = "SEARCH_UNAVAILABLE" if found["search_error"] else "NOT_FOUND"

        result["Причина"] = found["search_error"] or (
            "Публикация не найдена "
            "или совпадение недостаточно надёжное"
        )

        return result

    result["DOI"] = found["doi"]

    result["Найденное_название"] = found[
        "title_found"
    ]

    result["Издатель"] = found[
        "publisher"
    ]

    if max(found["match_score"], found.get("openalex_match_score", 0)) < RELIABLE_MATCH_SCORE:
        result.update(
            Решение="REVIEW",
            Статус_поиска="SEARCH_UNAVAILABLE" if found["search_error"] else "LOW_CONFIDENCE",
            Причина=found["search_error"] or "Недостаточно надёжное совпадение библиографических данных",
        )
        return result

    result["Статус_поиска"] = "FOUND"
    if not normalize_text(reference):
        result.update(Решение="REVIEW", Причина="Отсутствует текст реферата")
        return result

    original_abstract = found["abstract"]
    comparison = compare_abstracts(reference, original_abstract)
    matching_statuses = {"EXACT", "TRANSLATED"}
    alternate = found.get("alternate_abstract")
    if alternate and comparison["status"] not in matching_statuses:
        alternate_comparison = compare_abstracts(reference, alternate)
        if alternate_comparison["status"] in matching_statuses or (
            comparison["status"] == "DIFFERENT" and alternate_comparison["status"] == "REVIEW"
        ):
            comparison, original_abstract = alternate_comparison, alternate

    if comparison["status"] not in matching_statuses:
        response, page = publisher_page(found["doi"])
        if response is not None:
            result["URL_публикации"] = response.url
        elif found["doi"]:
            result["URL_публикации"] = "https://doi.org/" + quote(found["doi"], safe="/")

        if page is not None:
            for tag in page.find_all("meta", attrs={"name": re.compile(r"^citation_abstract$", re.I)}):
                abstract = tag.get("content", "").strip()
                if not abstract:
                    continue
                page_comparison = compare_abstracts(reference, abstract)
                if page_comparison["status"] != "NO_ABSTRACT":
                    comparison, original_abstract = page_comparison, abstract
                    break

    if comparison["status"] not in matching_statuses:
        for candidate in find_published_pdf(found["doi"], openalex, crossref, response, page):
            pdf_content = candidate.get("content") or fetch_pdf(candidate["url"])
            if pdf_content is None:
                continue

            pdf_abstracts = extract_abstracts_from_pdf(pdf_content)
            if not pdf_abstracts:
                continue

            # Совпадение с любой языковой версией исключает сохранение PDF.
            priorities = {"EXACT": 4, "TRANSLATED": 3, "REVIEW": 2, "DIFFERENT": 1, "NO_ABSTRACT": 0}
            comparison, original_abstract = max(
                ((compare_abstracts(reference, abstract), abstract) for abstract in pdf_abstracts),
                key=lambda pair: priorities[pair[0]["status"]],
            )
            if comparison["status"] == "DIFFERENT":
                pdf_name = (
                    safe_filename(row.get("ID", "article"))
                    + "_"
                    + safe_filename(title)
                    + ".pdf"
                )
                pdf_path = pdf_folder / pdf_name
                pdf_folder.mkdir(parents=True, exist_ok=True)
                pdf_path.write_bytes(pdf_content)
                result["PDF"] = str(pdf_path)
                result["URL_публикации"] = candidate["url"]
                result["Источник_PDF"] = candidate["source"]
                break
            if comparison["status"] in matching_statuses:
                break

    status = comparison["status"]
    result.update(
        Оригинальная_аннотация=original_abstract,
        Сходство=comparison["similarity"],
        Соответствие_предложений=comparison["alignment"],
        Статус_сравнения=status,
    )
    if status in matching_statuses:
        result.update(
            Решение="DELETE",
            Причина="Аннотация совпадает с рефератом или является вероятным переводом",
        )
    elif status == "DIFFERENT":
        result.update(
            Решение="KEEP",
            Причина=(
                "Различие подтверждено по издательскому PDF"
                if result["PDF"]
                else "Найденная аннотация отличается, различие по PDF не проверено"
            ),
        )
    else:
        result.update(
            Решение="REVIEW",
            Причина=(
                "Аннотация не найдена"
                if status == "NO_ABSTRACT"
                else "Неоднозначное совпадение аннотации и реферата"
            ),
        )

    return result


# =========================
# БЛОК 18. ОБРАБОТКА ОДНОГО EXCEL
# =========================

def process_excel_file(file_path):

    """
    Обрабатываем один Excel-файл.

    Исходная таблица не меняется.
    Результат сохраняется отдельно.
    """

    logger.info(
        f"Начало обработки: {file_path.name}"
    )

    # Для каждого файла создаётся собственная папка.

    file_output_folder = (
        OUTPUT_FOLDER / file_path.stem
    )

    pdf_folder = (
        file_output_folder / "PDF"
    )

    pdf_folder.mkdir(
        parents=True,
        exist_ok=True
    )

    # Читаем Excel.

    try:

        df = pd.read_excel(
            file_path,
            engine="openpyxl"
        )

    except Exception as error:

        logger.error(
            f"Не удалось прочитать {file_path.name}: {error}"
        )

        return

    # Проверяем наличие необходимых колонок.

    missing_columns = [
        column
        for column in REQUIRED_COLUMNS
        if column not in df.columns
    ]

    if missing_columns:

        logger.error(
            f"В файле отсутствуют колонки: {missing_columns}"
        )

        return

    # Создаём список результатов.

    results = []

    for _, row in tqdm(
        df.iterrows(),
        total=len(df),
        desc=file_path.name
    ):

        try:

            article_result = process_article(
                row,
                pdf_folder
            )

        except Exception as error:

            logger.exception(
                f"Ошибка обработки ID={row.get('ID')}: {error}"
            )

            article_result = {
                "Решение": "REVIEW",
                "Причина": f"Ошибка программы: {error}"
            }

        results.append(article_result)

        time.sleep(REQUEST_DELAY)

    # --------------------------------------------
    # 1. ОБЪЕДИНЯЕМ ИСХОДНЫЕ ДАННЫЕ
    #    С РЕЗУЛЬТАТАМИ ПРОВЕРКИ
    # --------------------------------------------

    results_df = pd.DataFrame(results, columns=list(EMPTY_RESULT))

    full_df = pd.concat(
        [
            df.reset_index(drop=True),
            results_df.reset_index(drop=True)
        ],
        axis=1
    )

    # --------------------------------------------
    # 2. СОЗДАЁМ ИТОГОВУЮ ТАБЛИЦУ
    # --------------------------------------------

    # Оставляем только KEEP.
    # REVIEW не удаляем автоматически.

    keep_df = full_df[
        full_df["Решение"] == "KEEP"
    ].copy()

    # REVIEW сохраняем отдельно.

    review_df = full_df[
        full_df["Решение"] == "REVIEW"
    ].copy()

    # DELETE сохраняем отдельно для контроля.

    deleted_df = full_df[
        full_df["Решение"] == "DELETE"
    ].copy()

    # --------------------------------------------
    # 3. СОХРАНЯЕМ EXCEL
    # --------------------------------------------

    keep_df.to_excel(
        file_output_folder / "Отобранные_статьи.xlsx",
        index=False
    )

    review_df.to_excel(
        file_output_folder / "Требуют_проверки.xlsx",
        index=False
    )

    deleted_df.to_excel(
        file_output_folder / "Удаленные_статьи.xlsx",
        index=False
    )

    full_df.to_excel(
        file_output_folder / "Полный_отчет.xlsx",
        index=False
    )

    # --------------------------------------------
    # 4. СТАТИСТИКА
    # --------------------------------------------

    statistics = {
        "Исходный_файл": file_path.name,
        "Всего_записей": len(df),
        "Оставлено": len(keep_df),
        "Удалено": len(deleted_df),
        "Требуют_проверки": len(review_df),
        "Скачано_PDF": int(
            keep_df["PDF"].astype(str).str.endswith(".pdf").sum()
        )
    }

    pd.DataFrame(
        [statistics]
    ).to_excel(
        file_output_folder / "Статистика.xlsx",
        index=False
    )

    logger.info(
        f"Завершено: {file_path.name}"
    )

    logger.info(
        f"Всего: {len(df)} | "
        f"Оставлено: {len(keep_df)} | "
        f"Удалено: {len(deleted_df)} | "
        f"Проверка: {len(review_df)}"
    )


# =========================
# БЛОК 19. ГЛАВНАЯ ФУНКЦИЯ
# =========================

def main():

    """
    Запускает обработку всех файлов
    из указанной папки.
    """

    if not INPUT_FOLDER.is_dir():

        raise FileNotFoundError(
            f"Папка не найдена: {INPUT_FOLDER}"
        )

    OUTPUT_FOLDER.mkdir(
        parents=True,
        exist_ok=True
    )

    # Получаем список файлов по шаблону.
    # Исключаем временные файлы Excel,
    # начинающиеся с ~$.

    files = [
        file
        for file in INPUT_FOLDER.glob(FILE_PATTERN)
        if file.is_file()
        and not file.name.startswith("~$")
    ]

    if not files:

        logger.warning(
            "Excel-файлы по заданному шаблону не найдены."
        )

        return

    logger.info(
        f"Найдено файлов: {len(files)}"
    )

    # Каждый файл обрабатывается независимо.

    for file_path in files:

        try:

            process_excel_file(file_path)

        except Exception as error:

            logger.exception(
                f"Критическая ошибка в файле "
                f"{file_path.name}: {error}"
            )

    logger.info(
        "ОБРАБОТКА ВСЕХ ФАЙЛОВ ЗАВЕРШЕНА."
    )


# =========================
# БЛОК 20. ЗАПУСК
# =========================

if __name__ == "__main__":

    main()
