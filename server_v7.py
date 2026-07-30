import os
import json
import re
import ast
import tempfile
import uuid
import asyncio
import logging
import math
import time
import pathlib
import mimetypes
import zipfile
from io import BytesIO
from typing import List, Dict, Any, Tuple, Optional

import httpx
import pandas as pd
import docx
import PyPDF2

from zipfile import ZipFile
from fastapi import FastAPI, Request, BackgroundTasks
from fastapi.responses import Response, FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field
from openai import AsyncOpenAI




LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO").upper()
logging.basicConfig(
    level=getattr(logging, LOG_LEVEL, logging.INFO),
    format="%(asctime)s [%(levelname)s] %(name)s - %(message)s"
)
class CollectorHTTPHandler(logging.Handler):
    def __init__(self, collector_url: str, service: str):
        super().__init__(level=logging.ERROR)
        self.url = f"{collector_url}/v3/log/error"
        self.service = service
        self._fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s - %(message)s")

    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = self._fmt.format(record)
            payload = {
                "service": self.service,
                "message": msg,
                "context": {"logger": record.name},
                "stack": None,
            }
            if record.exc_info:
                try:
                    payload["stack"] = logging.Formatter().formatException(record.exc_info)
                except Exception:
                    payload["stack"] = None

            try:
                
                import asyncio
                loop = None
                try:
                    loop = asyncio.get_running_loop()
                except RuntimeError:
                    loop = None
                if loop and loop.is_running():
                    loop.create_task(self._apost(payload))
                else:
                    asyncio.run(self._apost(payload))
            except Exception:
                
                httpx.post(self.url, json=payload, timeout=2)
        except Exception:
            pass

    async def _apost(self, payload):
        try:
            async with httpx.AsyncClient() as hc:
                await hc.post(self.url, json=payload, timeout=2)
        except Exception:
            pass

logging.getLogger().addHandler(CollectorHTTPHandler("http://collector_data:8070", "server"))

logger = logging.getLogger(__name__)

logger.info("Starting up the application...")
logger.info("Proxy for first request is set.")




client = AsyncOpenAI(api_key="", base_url="")
logger.info("OpenAI client initialized with proxy environment variables.")
logger.info("Proxy environment variables cleared.")




app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["GET", "POST"],
    allow_headers=["*"],
    allow_credentials=True
)
logger.info("CORS middleware added.")




EXTERNAL_API_KEY = ""
COLLECTOR_URL = os.getenv("COLLECTOR_URL", "http://collector_data:8070")
TASK_TIMEOUT_SECONDS = int(os.getenv("PARSE_EMAIL_TASK_TIMEOUT_SECONDS", "420"))
ATTACHMENT_DOWNLOAD_TIMEOUT_SECONDS = int(os.getenv("ATTACHMENT_DOWNLOAD_TIMEOUT_SECONDS", "90"))
OPENAI_REQUEST_TIMEOUT_SECONDS = int(os.getenv("OPENAI_REQUEST_TIMEOUT_SECONDS", "120"))
INTERNAL_SEARCH_TIMEOUT_SECONDS = int(os.getenv("INTERNAL_SEARCH_TIMEOUT_SECONDS", "90"))
PRICE_LOOKUP_TIMEOUT_SECONDS = int(os.getenv("PRICE_LOOKUP_TIMEOUT_SECONDS", "60"))

tasks_storage: Dict[str, Dict[str, Any]] = {}


def _now_ts() -> float:
    return time.time()


def _set_task(task_id: str, payload: Dict[str, Any], preserve_terminal: bool = False) -> None:
    now = _now_ts()
    existing = tasks_storage.get(task_id, {})
    if preserve_terminal and existing.get("status") in {"done", "error"}:
        return
    created_at = existing.get("created_at", now)
    entry = dict(existing)
    entry.update(payload)
    entry["created_at"] = created_at
    entry["updated_at"] = now
    entry["elapsed_seconds"] = int(now - created_at)
    entry["timeout_seconds"] = TASK_TIMEOUT_SECONDS
    tasks_storage[task_id] = entry


def _mark_task_timeout_if_needed(task_id: str) -> bool:
    entry = tasks_storage.get(task_id)
    if not entry or entry.get("status") not in {"accepted", "in_progress"}:
        return False
    created_at = float(entry.get("created_at") or _now_ts())
    elapsed = int(_now_ts() - created_at)
    if elapsed <= TASK_TIMEOUT_SECONDS:
        entry["elapsed_seconds"] = elapsed
        return False
    _set_task(
        task_id,
        {
            "status": "error",
            "stage": "timeout",
            "result": None,
            "error": f"Превышено время обработки ({TASK_TIMEOUT_SECONDS} сек.). Повторите распознавание или проверьте доступность AI-сервиса и вложений.",
            "timed_out": True,
        },
    )
    logger.warning("Task %s timed out after %s seconds", task_id, elapsed)
    return True





def extract_json_str(raw_answer: str) -> str:
    logger.debug(f"Raw answer before cleanup:\n{raw_answer}")
    cleaned = re.sub(r"```$", "", re.sub(r"^```(\w+)?", "", raw_answer.strip()).strip()).strip()
    logger.debug(f"Cleaned JSON string:\n{cleaned}")
    return cleaned


class EmailText(BaseModel):
    text: str


class EmailRequest(BaseModel):
    text: str
    attachments: List[str] = Field(default_factory=list)


class InvoiceRequest(BaseModel):
    task_id: str
    inn: str
    deal_id: Optional[str] = None
    selected_products: List[Dict[str, Any]] = Field(default_factory=list)
    
    full_table: List[Dict[str, Any]] = Field(default_factory=list)


CYR_TO_LAT_MAP = {
    'А': 'A', 'В': 'B', 'С': 'C', 'Е': 'E', 'Н': 'H',
    'К': 'K', 'М': 'M', 'О': 'O', 'Р': 'P', 'Т': 'T', 'Х': 'X',
    'а': 'a', 'в': 'b', 'с': 'c', 'е': 'e', 'н': 'h',
    'к': 'k', 'м': 'm', 'о': 'o', 'р': 'p', 'т': 't', 'х': 'x'
}

WORD_LIKE_EXTS = {".docx", ".doc", ".rtf", ".docm", ".dot", ".dotx"}
UNSUPPORTED_WORD_MARKER = "__UNSUPPORTED_WORD_DOC__"

WORD_LIKE_CTYPES = {
    "application/msword",
    "application/rtf",
    "text/rtf",
    "application/x-rtf",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "application/vnd.ms-word.document.macroEnabled.12",
    "application/vnd.ms-word.template.macroEnabled.12",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template",
}


def convert_cyrillic_to_latin(s: str) -> str:
    result_chars = []
    for ch in s:
        if ch in CYR_TO_LAT_MAP:
            result_chars.append(CYR_TO_LAT_MAP[ch])
        else:
            result_chars.append(ch)
    return "".join(result_chars)





import cgi
import urllib.parse

_illegal = re.compile(r'[<>:"/\\|?*\x00-\x1F]')


def _sanitize(name: str, max_len: int = 255) -> str:
    name = _illegal.sub("_", name).strip().strip(".")
    if not name:
        name = f"file_{uuid.uuid4().hex}"
    return name[:max_len]


def _df_to_lines(df: pd.DataFrame) -> List[str]:
    rows = []
    for row in df.itertuples(index=False, name=None):
        cells = []
        for x in row:
            if x is None:
                cells.append("")
            else:
                try:
                    if isinstance(x, float) and math.isnan(x):
                        cells.append("")
                    else:
                        cells.append(str(x))
                except Exception:
                    cells.append(str(x))
        rows.append(" ".join(cells))
    return rows


def _get_filename(cd_header: str, url: str) -> str:
    if cd_header:
        _, params = cgi.parse_header(cd_header)
        filename = params.get("filename")
        if not filename and "filename*" in params:
            enc = params["filename*"]
            charset, _, encoded = enc.partition("''")
            try:
                filename = urllib.parse.unquote(encoded, encoding=charset or "utf-8")
            except LookupError:
                filename = urllib.parse.unquote(encoded)
        if filename:
            return _sanitize(filename)
    tail = pathlib.Path(urllib.parse.urlsplit(url).path).name
    if tail:
        return _sanitize(tail)
    return f"file_{uuid.uuid4().hex}"


ATTACH_SAVE_DIR = "/tmp/attachments"





def _docx_to_text(path: str) -> str:
    d = docx.Document(path)
    parts = []
    
    parts.extend(p.text for p in d.paragraphs if p.text)
    
    for tbl in d.tables:
        for row in tbl.rows:
            cells = [c.text.strip() if c and c.text else "" for c in row.cells]
            if any(cells):
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def _pdf_to_text(path: str) -> str:
    text = ""
    
    try:
        with open(path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            for page in reader.pages:
                text += (page.extract_text() or "") + "\n"
    except Exception as e:
        logger.info("PyPDF2 failed: %s", e)

    
    if len(text.strip()) < 50:
        try:
            from pdfminer.high_level import extract_text as pdfminer_extract
            text2 = pdfminer_extract(path) or ""
            if len(text2.strip()) > len(text.strip()):
                text = text2
        except Exception as e:
            logger.info("pdfminer fallback failed: %s", e)

    
    if len(text.strip()) < 50:
        try:
            from pdf2image import convert_from_path
            import pytesseract
            pages = convert_from_path(path, dpi=200)
            ocr_parts = []
            for img in pages[:50]:  
                ocr_parts.append(pytesseract.image_to_string(img, lang="rus+eng"))
            ocr_text = "\n".join(ocr_parts)
            if len(ocr_text.strip()) > len(text.strip()):
                text = ocr_text
                logger.info("OCR extracted %d chars from PDF", len(text))
        except Exception as e:
            logger.info("OCR fallback failed: %s", e)

    return text

def _scan_excel_cells_text(path: str, max_rows: int = 50000, max_cols: int = 256) -> str:
    """Читает все непустые ячейки Excel/Excel-like и возвращает их построчно как текст."""
    ext = pathlib.Path(path).suffix.lower()
    lines = []

    try:
        if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            from openpyxl import load_workbook
            wb = load_workbook(path, data_only=True, read_only=True)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True, max_row=max_rows, max_col=max_cols):
                    vals = []
                    for v in row:
                        if v is None:
                            continue
                        if isinstance(v, float):
                            
                            vals.append(str(int(v)) if v.is_integer() else str(v))
                        else:
                            s = str(v).strip()
                            if s:
                                vals.append(s)
                    if vals:
                        lines.append(" ".join(vals))

        elif ext == ".xlsb":
            
            try:
                from pyxlsb import open_workbook
                with open_workbook(path) as wb:
                    for name in wb.sheets:
                        with wb.get_sheet(name) as sh:
                            for row in sh.rows():
                                vals = []
                                for c in row:
                                    v = c.v
                                    if v is None:
                                        continue
                                    if isinstance(v, float):
                                        vals.append(str(int(v)) if v.is_integer() else str(v))
                                    else:
                                        s = str(v).strip()
                                        if s:
                                            vals.append(s)
                                if vals:
                                    lines.append(" ".join(vals))
            except Exception as e:
                logger.info("pyxlsb fallback failed: %s", e)

        elif ext == ".xls":
            try:
                import xlrd
                book = xlrd.open_workbook(path)
                for sh in book.sheets():
                    for r in range(sh.nrows):
                        vals = []
                        for c in range(sh.ncols):
                            v = sh.cell_value(r, c)
                            if v in ("", None):
                                continue
                            if isinstance(v, float) and v.is_integer():
                                vals.append(str(int(v)))
                            else:
                                s = str(v).strip()
                                if s:
                                    vals.append(s)
                        if vals:
                            lines.append(" ".join(vals))
            except Exception as e:
                logger.info("xlrd fallback failed: %s", e)

        elif ext == ".ods":
            
            try:
                df_map = pd.read_excel(path, sheet_name=None, dtype=str, engine="odf", header=None)
                for _, df in df_map.items():
                    for row in df.itertuples(index=False, name=None):
                        vals = [str(v).strip() for v in row if v not in (None, float("nan")) and str(v).strip()]
                        if vals:
                            lines.append(" ".join(vals))
            except Exception as e:
                logger.info("odf pandas fallback failed: %s", e)

    except Exception as e:
        logger.info("scan_excel_cells_text failed: %s", e)

    return "\n".join(lines)


def _excel_to_text(path: str, ext: str) -> str:
    ext = ext.lower()
    
    text = _scan_excel_cells_text(path)
    if text.strip():
        return text

    
    try:
        engine = None
        if ext == ".xlsb":
            engine = "pyxlsb"
        elif ext == ".xls":
            engine = "xlrd"
        elif ext == ".ods":
            engine = "odf"
        elif ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            engine = "openpyxl"

        wb = pd.read_excel(path, sheet_name=None, dtype=str, engine=engine, header=None)
        lines = []
        for _, df in wb.items():
            for row in df.itertuples(index=False, name=None):
                vals = []
                for v in row:
                    if v is None:
                        continue
                    s = str(v).strip()
                    if s and s.lower() != "nan":
                        vals.append(s)
                if vals:
                    lines.append(" ".join(vals))
        return "\n".join(lines)
    except Exception as e:
        logger.info("excel pandas header=None fallback failed: %s", e)

    return ""



def _zip_to_text(path: str) -> str:
    parts = []
    with zipfile.ZipFile(path) as zf:
        for zi in zf.infolist():
            if zi.is_dir():
                continue
            name = zi.filename
            low = name.lower()
            if not any(low.endswith(suf) for suf in (
                    ".pdf", ".docx", ".xlsx", ".xlsm", ".xls", ".xlsb", ".ods", ".csv", ".txt"
            )):
                continue
            with zf.open(zi) as f:
                tmp = pathlib.Path(ATTACH_SAVE_DIR) / f"zip_{uuid.uuid4().hex}_{pathlib.Path(name).name}"
                with open(tmp, "wb") as out:
                    out.write(f.read())
                parts.append(_dispatch_by_path(str(tmp)))
                try:
                    os.remove(tmp)
                except Exception:
                    pass
    return "\n\n".join(p for p in parts if p)


def _dispatch_by_path(path_str: str) -> str:
    ext = pathlib.Path(path_str).suffix.lower()
    if ext in WORD_LIKE_EXTS:
        return UNSUPPORTED_WORD_MARKER

    if ext == ".pdf":
        return _pdf_to_text(path_str)
    if ext == ".docx":
        return UNSUPPORTED_WORD_MARKER
    if ext in {".csv", ".txt"}:
        try:
            with open(path_str, "r", encoding="utf-8", errors="ignore") as f:
                return f.read()
        except Exception:
            try:
                with open(path_str, "r", encoding="cp1251", errors="ignore") as f:
                    return f.read()
            except Exception:
                return ""
    if ext in {".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".xlsb", ".ods"}:
        return _excel_to_text(path_str, ext)
    if ext == ".zip":
        return _zip_to_text(path_str)
    return ""


async def extract_text_from_attachment(
        http_client: httpx.AsyncClient,
        url: str,
        save_dir: str = ATTACH_SAVE_DIR
) -> Tuple[str, str]:
    """Стабильное скачивание + извлечение текста, поддержка PDF/DOCX/Excel/ZIP/CSV/TXT."""
    try:
        os.makedirs(save_dir, exist_ok=True)
        async with http_client.stream(
            "GET",
            url,
            timeout=ATTACHMENT_DOWNLOAD_TIMEOUT_SECONDS,
            follow_redirects=True,
        ) as r:
            if r.status_code not in (200, 206):
                logger.warning("Failed to fetch %s: %s", url, r.status_code)
                return "", ""
            cd = r.headers.get("content-disposition", "")
            ctype = (r.headers.get("content-type") or "").lower()
            fname = _get_filename(cd, url)
            if "." not in fname:
                ext = mimetypes.guess_extension(ctype) or ".bin"
                fname += ext
            file_path = pathlib.Path(save_dir) / fname
            with open(file_path, "wb") as f:
                async for chunk in r.aiter_bytes():
                    f.write(chunk)
        path_str = str(file_path)
        try:
            size = os.path.getsize(path_str)
            logger.info("Downloaded %s -> %s (%d bytes)", url, path_str, size)
        except Exception:
            pass

        extracted = _dispatch_by_path(path_str)
        logger.info("Extracted text length for %s: %d chars", path_str, len(extracted))
        return extracted, path_str

    except Exception as e:
        logger.exception("extract_text_from_attachment: %s", e)
        return "", ""





def _pick_found_product_from_result_text(t: str):
    if not isinstance(t, str):
        return None
    m = re.search(r'Найденный товар:\s*(\{.*?\})', t, flags=re.DOTALL)
    if not m:
        return None
    payload = m.group(1)
    try:
        return json.loads(payload)
    except json.JSONDecodeError:
        return None





async def fetch_article_for_product(http_client: httpx.AsyncClient, product: dict, api_key: str) -> dict:
    
    if "recognized_name" not in product or not product.get("recognized_name"):
        product["recognized_name"] = product.get("raw_name") or product.get("name", "")
    name_for_search = product.get("recognized_name") or product.get("name", "")
    product.setdefault("raw_name", product.get("raw_name") or product.get("name", ""))

    logger.info(f"Fetching article for product name='{name_for_search}'...")
    try:
        resp = await http_client.post(
            "http://main_ai:8052/search",
            json={"query": name_for_search, "key": api_key},
            timeout=INTERNAL_SEARCH_TIMEOUT_SECONDS
        )
        if resp.status_code != 200:
            product["article"] = f"search error: {resp.status_code}"
            return product
        data = resp.json()
        
        product["_rag_top"] = data.get("top") or []
        product["_llm_instruction"] = data.get("llm_instruction")

        chosen = _pick_found_product_from_result_text(data.get("result", ""))

        if not chosen:
            top = data.get("top") or []
            if isinstance(top, list) and top:
                chosen = top[0]

        if chosen:
            raw_article = str(chosen.get("article", "неизвестно"))
            article_converted = convert_cyrillic_to_latin(raw_article)
            product["article"] = article_converted
        else:
            product["article"] = "No match"

    except Exception as ex:
        product["article"] = f"search request error: {ex}"
        return product

    article_val = product.get("article", "")
    if not article_val or ("error" in str(article_val).lower()) or (article_val == "No match"):
        product["article"] = "ANN"
        product.setdefault("price", 0)
        return product

    
    try:
        body_data = {"artikul": article_val}
        resp2 = await http_client.request(
            method="GET",
            url="",
            content=json.dumps(body_data),
            headers={"Content-Type": "application/json"},
            timeout=PRICE_LOOKUP_TIMEOUT_SECONDS,
            auth=("", "")
        )
        if resp2.status_code != 200:
            product["price"] = "1"
            return product
        price_data = resp2.json()
        new_name = price_data.get("name", product.get("name", ""))
        new_price = price_data.get("price", 0)
        product["name"] = new_name
        product["price"] = new_price
    except Exception as ex2:
        product["price"] = f"price request error: {ex2}"
    return product





import orjson


def load_product_names_from_json(json_path: str) -> List[str]:
    try:
        with open(json_path, "rb") as f:
            data = orjson.loads(f.read())
    except FileNotFoundError:
        logger.warning("PRODUCT_NAME_HINT source file not found: %s", json_path)
        return []
    except Exception as e:
        logger.warning("Failed to load PRODUCT_NAME_HINT from %s: %s", json_path, e)
        return []
    names = set()
    for cat in data:
        for subcat in cat.get("subcategories", []):
            nm = (subcat.get("name", "") or "").strip()
            if nm:
                names.add(nm)
            for tag in subcat.get("search_tags", []) or []:
                if tag:
                    names.add(tag.strip())
    return sorted(filter(None, names))


PRODUCT_NAME_HINT = load_product_names_from_json("../../../Downloads/Telegram Desktop/categories_with_seo_v3.json")




DOCS_ITEMS: List[Dict[str, str]] = []
DOCS_BY_ARTICLE: Dict[str, Dict[str, str]] = {}


def load_docs_jsonl(path: str = "docs.jsonl") -> None:
    global DOCS_ITEMS, DOCS_BY_ARTICLE
    DOCS_ITEMS = []
    DOCS_BY_ARTICLE = {}
    try:
        with open(path, "rb") as f:
            for raw in f:
                line = raw.strip()
                if not line:
                    continue
                obj = None
                try:
                    obj = orjson.loads(line)
                except Exception:
                    try:
                        obj = json.loads(line.decode("utf-8", "ignore"))
                    except Exception:
                        continue
                if not isinstance(obj, dict):
                    continue
                art = obj.get("article") or obj.get("artikul") or obj.get("articul") or obj.get("doc_id") or obj.get(
                    "sku") or obj.get("id")
                name = obj.get("name") or obj.get("product_name") or obj.get("title")
                if not art or not name:
                    continue
                art = str(art).strip()
                name = str(name).strip()
                if not art or not name:
                    continue
                item = {
                    "article": art,
                    "name": name,
                    "article_lc": art.lower(),
                    "name_lc": name.lower(),
                }
                DOCS_ITEMS.append(item)
                DOCS_BY_ARTICLE.setdefault(art.lower(), item)
        logger.info("Loaded %d products from docs.jsonl", len(DOCS_ITEMS))
    except FileNotFoundError:
        logger.warning("docs.jsonl not found. Autocomplete will be empty.")
    except Exception as e:
        logger.exception("Failed to load docs.jsonl: %s", e)



load_docs_jsonl()




PRODUCTS_TOOL = {
    "type": "function",
    "function": {
        "name": "return_products",
        "description": "Extracts products mentioned in the text with their quantities.",
        "parameters": {
            "type": "object",
            "additionalProperties": False,
            "properties": {
                "products": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "additionalProperties": False,
                        "required": ["name", "quantity"],
                        "properties": {
                            "name": {"type": "string", "minLength": 1},
                            "quantity": {"type": "number"}
                        }
                    }
                }
            },
            "required": ["products"]
        }
    }
}

PRODUCTS_JSON_SCHEMA = {
    "type": "json_schema",
    "json_schema": {
        "name": "products_payload",
        "strict": True,
        "schema": {
            "type": "object",
            "additionalProperties": False,
            "properties": {
                "products": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "additionalProperties": False,
                        "required": ["name", "quantity"],
                        "properties": {
                            "name": {"type": "string", "minLength": 1},
                            "quantity": {"type": "number"}
                        }
                    }
                }
            },
            "required": ["products"]
        }
    }
}


async def extract_products_structured(client: AsyncOpenAI, model: str, prompt: str) -> List[Dict[str, Any]]:
    
    try:
        resp = await client.chat.completions.create(
            model=model,
            temperature=1,
            messages=[
                {
                    "role": "system",
                    "content": prompt
                },
                {"role": "user", "content": prompt}
            ],
            tools=[PRODUCTS_TOOL],
            tool_choice={"type": "function", "function": {"name": "return_products"}},
            timeout=OPENAI_REQUEST_TIMEOUT_SECONDS,
        )
        print(resp)
        choice = resp.choices[0]
        tcalls = getattr(choice.message, "tool_calls", None) or []
        for tc in tcalls:
            fn = getattr(tc, "function", None)
            if fn and getattr(fn, "name", "") == "return_products":
                args_raw = getattr(fn, "arguments", "") or "{}"
                data = json.loads(args_raw)
                products = data.get("products", [])
                if isinstance(products, list):
                    return products
    except Exception as e:
        logger.warning("Function calling not available or failed: %s", e)

    
    try:
        resp = await client.chat.completions.create(
            model=model,
            temperature=1,
            messages=[
                {
                    "role": "system",
                    "content": prompt
                },
                {"role": "user", "content": prompt}
            ],
            response_format=PRODUCTS_JSON_SCHEMA,
            timeout=OPENAI_REQUEST_TIMEOUT_SECONDS,
        )
        print(resp)
        content = resp.choices[0].message.content or "{}"
        data = json.loads(content)
        products = data.get("products", [])
        if isinstance(products, list):
            return products
    except Exception as e:
        logger.warning("Structured outputs not available or failed: %s", e)

    
    try:
        resp = await client.chat.completions.create(
            model=model,
            temperature=1,
            messages=[
                {"role": "system", "content": "Отвечай только JSON с ключом 'products'."},
                {"role": "user", "content": prompt}
            ],
            timeout=OPENAI_REQUEST_TIMEOUT_SECONDS,
        )
        raw = resp.choices[0].message.content.strip()
        js = extract_json_str(raw)
        data = json.loads(js)
        products = data.get("products", [])
        if isinstance(products, list):
            return products
    except Exception as e:
        logger.warning("Legacy JSON parse failed: %s", e)
    return []





def normalize_products(products: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    norm = []
    for p in products:
        name = str(p.get("name", "")).strip()
        if not name:
            continue
        qty = p.get("quantity", 1)
        try:
            qty = int(qty) if float(qty).is_integer() else float(qty)
        except Exception:
            qty = 1
        
        raw_nm = name
        rec_nm = p.get("recognized_name") or name
        item = {
            "name": name,
            "quantity": qty,
            "raw_name": raw_nm,
            "recognized_name": rec_nm
        }
        
        for k, v in p.items():
            if k not in {"name", "quantity", "raw_name", "recognized_name"}:
                item[k] = v
        norm.append(item)
    return norm


def _merge_duplicates(products: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    acc: Dict[str, Dict[str, Any]] = {}
    for p in products:
        key = re.sub(r"\s+", " ", p.get("name", "").strip().lower())
        if not key:
            continue
        if key not in acc:
            acc[key] = dict(p)
        else:
            try:
                q_old = acc[key].get("quantity", 0) or 0
                q_new = p.get("quantity", 0) or 0
                acc[key]["quantity"] = q_old + q_new
            except Exception:
                pass
    return list(acc.values())





QUANTITY_HEADERS = {"кол-во", "количество", "qty", "quantity", "колич.", "amount", "q-ty"}
NAME_HEADERS = {"наименование", "наимен.", "name", "товар", "позиция", "описание", "product"}
ARTICLE_HEADERS = {"артикул", "sku", "код", "код товара", "article"}


def _excel_to_products(path: str) -> Optional[List[Dict[str, Any]]]:
    ext = pathlib.Path(path or "").suffix.lower()
    if ext not in {".xlsx", ".xlsm", ".xls", ".xlsb", ".ods", ".csv"}:
        return None
    try:
        if ext == ".csv":
            df = pd.read_csv(path, dtype=str)
            sheets = {"csv": df}
        else:
            engine = None
            if ext == ".xlsb":
                engine = "pyxlsb"
            elif ext == ".xls":
                engine = "xlrd"
            elif ext == ".ods":
                engine = "odf"
            elif ext in {".xlsx", ".xlsm"}:
                engine = "openpyxl"
            wb = pd.read_excel(path, sheet_name=None, dtype=str, engine=engine)
            sheets = wb
    except Exception as e:
        logger.info("Direct Excel->products parse failed for %s: %s", path, e)
        return None

    out: List[Dict[str, Any]] = []
    for _, df in sheets.items():
        cols = {str(c).strip().lower(): c for c in df.columns if isinstance(c, str)}
        name_col = next((cols[c] for c in cols if c in NAME_HEADERS), None)
        qty_col = next((cols[c] for c in cols if c in QUANTITY_HEADERS), None)
        art_col = next((cols[c] for c in cols if c in ARTICLE_HEADERS), None)
        if not name_col or not qty_col:
            continue
        for _, row in df.iterrows():
            name = str(row.get(name_col, "")).strip()
            qty = str(row.get(qty_col, "")).strip().replace(",", ".")
            if not name:
                continue
            try:
                qv_float = float(re.sub(r"[^\d.]", "", qty)) if qty else 1.0
                qv = int(qv_float) if float(qv_float).is_integer() else qv_float
            except Exception:
                qv = 1
            item: Dict[str, Any] = {
                "name": name,
                "quantity": qv,
                "raw_name": name,
                "recognized_name": name
            }
            if art_col:
                art = str(row.get(art_col, "")).strip()
                if art:
                    item["article"] = convert_cyrillic_to_latin(art)
            out.append(item)
    return out or None





def _chunk_text(
        s: str,
        max_chars: int = 32000,
        overlap: int = 1200,
        min_chunk: int = 31000
) -> List[str]:
    if not s:
        return []
    if max_chars <= 0:
        max_chars = 12000
    if overlap < 0:
        overlap = 0
    if overlap >= max_chars:
        overlap = max_chars // 10

    n = len(s)
    if n <= max_chars:
        return [s]

    if min_chunk <= 0 or min_chunk > max_chars:
        min_chunk = max(1, max_chars // 3)

    stride = max_chars - overlap
    ws_pat = re.compile(r"\s")

    chunks: List[str] = []
    i = 0

    while i < n:
        if n - i <= max_chars:
            chunks.append(s[i:n])
            break

        hard_j = min(n, i + max_chars)
        scan_start = min(n, i + max(min_chunk, int(max_chars * 0.5), stride))
        scan_end = hard_j

        cut = None
        if scan_start < scan_end:
            window = s[scan_start:scan_end]
            last_m = None
            for m in ws_pat.finditer(window):
                last_m = m
            if last_m is not None:
                cut = scan_start + last_m.start()

        if cut is None:
            cut = hard_j

        if cut - i < stride:
            cut = hard_j

        chunk = s[i:cut]
        if not chunk:
            cut = min(n, i + stride)
            chunk = s[i:cut]

        chunks.append(chunk)

        new_i = max(i + stride, cut - overlap)
        if new_i <= i:
            new_i = i + stride
        i = new_i

    return chunks





async def parse_email_logic(task_id: str, email_text: str, attachment_urls: List[str]):
    _set_task(task_id, {"status": "in_progress", "stage": "ai", "result": None})
    logger.debug("Attachment URLs: %s", attachment_urls)
    try:
        attachments_text = ""
        texts_and_paths: List[Tuple[str, str]] = []
        if attachment_urls:
            async with httpx.AsyncClient() as hc:
                texts_and_paths = await asyncio.gather(
                    *[extract_text_from_attachment(hc, u) for u in attachment_urls]
                )
            unsupported_files = []
            for t, pth in texts_and_paths:
                if t == UNSUPPORTED_WORD_MARKER:
                    try:
                        unsupported_files.append(pathlib.Path(pth).name)
                    except Exception:
                        unsupported_files.append("(неизвестное имя файла)")
            if unsupported_files:
                _set_task(
                    task_id,
                    {
                        "status": "error",
                        "stage": "attachments",
                        "error": "Файлы Word не поддерживаются для распознавания: " + ", ".join(unsupported_files),
                    },
                    preserve_terminal=True,
                )
                return
            texts = [t for t, _ in texts_and_paths if t]
            if texts:
                attachments_text = "\n\nТекст из вложений:\n" + "\n\n".join(texts)

        
        found_products: List[Dict[str, Any]] = []


        full_text = (email_text or "") + "   РАЗДЕЛИТЕЛЬ ТЕКСТА   " + (attachments_text or "")
        chunks = _chunk_text(full_text, max_chars=12000, overlap=1200)

        logger.info("Email text length: %d", len(email_text or ""))
        logger.info("Attachments combined length: %d", len(attachments_text or ""))
        logger.info("Total text length: %d; chunks: %d", len(full_text), len(chunks))

        for idx, chunk in enumerate(chunks):
            if _mark_task_timeout_if_needed(task_id):
                return
            set_stage(task_id, f"ai_chunk_{idx + 1}/{len(chunks)}")

            norm_chunk = convert_cyrillic_to_latin(chunk)

            prompt = (
                """Ты извлекаешь товарные позиции и количества из неструктурированного текста.

                ТВОЯ ЗАДАЧА:
                Вернуть список товаров в виде объектов {name, quantity}.

                ЖЁСТКИЕ ПРАВИЛА:
                1) Не выдумывай товары — извлекай только реально присутствующие. Количество возвращаемых позиций должно быть ровно такое же, как и в полученном тексте.
                2) Названия могут быть:
                   • обычными словами ,
                   • сочетаниями слов и кода, размеров ,
                   • только кодами или короткими обозначениями.
                3) Если количество не указано явно, считай его равным 1.
                4) Не объединяй одинаковые позиции — даже если они повторяются, оставляй их отдельно.
                5) Также в тексте могут присутствовать артикулы номенклатур вида MJ89 PMC6049 и так далее, их тоже к названию товара добавляй!
                ФОРМАТ ОТВЕТА:
                • Если доступен инструмент return_products — вызови его с {products: [{name, quantity}, ...]}.
                • Иначе верни строго JSON { "products": [...] } без текста вокруг.

                """
                "Текст:\n"
                f"\"\"\"{chunk}\"\"\"\n\n"

            )
            try:
                products_raw = await extract_products_structured(client, "h3-x", prompt)
                products = normalize_products(products_raw)
                if products:
                    found_products.extend(products)
                    logger.info(f"Найдено {len(products)} товаров в чанке {idx + 1}")
            except Exception as e:
                logger.warning(f"Ошибка обработки чанка {idx + 1}: {e}")
                continue
            if _mark_task_timeout_if_needed(task_id):
                return


        if not found_products:
            _set_task(task_id, {"status": "done", "result": {"products": []}}, preserve_terminal=True)
            return

        if _mark_task_timeout_if_needed(task_id):
            return
        set_stage(task_id, "lookup")
        async with httpx.AsyncClient() as hc:
            coros = [fetch_article_for_product(hc, p, EXTERNAL_API_KEY) for p in found_products]
            res = await asyncio.gather(*coros)

        
        for i, p in enumerate(res):
            p["item_id"] = f"{task_id}:{i}"

        
        try:
            payload = {
                "session_id": task_id,
                "deal_id": None,
                "items": []
            }
            for i, p in enumerate(res):
                payload["items"].append({
                    "item_id": p.get("item_id"),
                    "order": i,
                    "user_query": p.get("recognized_name") or p.get("name") or "",
                    "rag_candidates": p.get("_rag_top") or [],
                    "llm_instruction": p.get("_llm_instruction"),
                    "chosen": {
                        "article": p.get("article"),
                        "name": p.get("name"),
                        "category": p.get("category"),
                        "price": p.get("price"),
                    },
                    "correct_answer": None,
                    "meta": {}
                })
            async with httpx.AsyncClient() as hc:
                await hc.post(f"{COLLECTOR_URL}/v3/log/recognition_batch", json=payload, timeout=10)
        except Exception as _:
            pass

        _set_task(task_id, {"status": "done", "result": {"products": res}}, preserve_terminal=True)
    except Exception as exc:
        logger.exception("parse_email_logic failed for task %s", task_id)
        _set_task(
            task_id,
            {"status": "error", "result": None, "error": str(exc)},
            preserve_terminal=True,
        )





def extract_order_number_from_pdf(pdf_path: str) -> Optional[str]:
    try:
        text = _pdf_to_text(pdf_path)
        match = re.search(r'Заказ клиента №\s+([^\s]+)', text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
        return None
    except Exception as e:
        logger.error(f"Ошибка при извлечении номера из PDF: {e}")
        return None


@app.get("/v3/api/stats")
async def ui_stats():
    async with httpx.AsyncClient() as hc:
        r = await hc.get(f"{COLLECTOR_URL}/v3/stats/summary", timeout=10)
    return JSONResponse(status_code=r.status_code, content=r.json())

@app.get("/v3/api/errors")
async def ui_errors(limit: int = 200):
    async with httpx.AsyncClient() as hc:
        r = await hc.get(f"{COLLECTOR_URL}/v3/log/errors", params={"limit": limit}, timeout=10)
    return JSONResponse(status_code=r.status_code, content=r.json())




@app.post("/v3/api/create_invoice")
async def create_invoice(data: InvoiceRequest):
    task_id = data.task_id
    inn = data.inn.strip()
    deal_id = data.deal_id or ""
    t = tasks_storage.get(task_id)
    if not (t and t.get("status") == "done" and t.get("result")):
        return {"status": "error", "message": "Нет готовых данных для этого task_id"}

    products = data.selected_products or t["result"].get("products", [])
    full_table = data.full_table or t["result"].get("products", [])
    if not products:
        return {"status": "error", "message": "Список товаров пуст."}

    body = {
        "guid": "",
        "partner": "",
        "inn": inn,
        "id_b24": deal_id,
        "RowZakaz": [{
            "guid": p.get("article", ""),
            "quantity": str(p.get("quantity", 0)),
            "price": str(p.get("price", 0))
        } for p in products]
    }

    
    try:
        fin_payload = {
            "session_id": task_id,
            "items": [
                {
                    "item_id": r.get("item_id"),
                    "correct_answer": {
                        "article": r.get("article"),
                        "name": r.get("name"),
                        "quantity": r.get("quantity"),
                        "price": r.get("price")
                    }
                } for r in full_table
            ],
            "raw_table": full_table
        }
        async with httpx.AsyncClient() as hc:
            await hc.post(f"{COLLECTOR_URL}/v3/log/finalize_table", json=fin_payload, timeout=10)
    except Exception:
        pass

    url_1c = "http://"
    async with httpx.AsyncClient() as hc:
        resp = await hc.post(url_1c, json=body, auth=("", ""), timeout=120)

    print(body)
    if resp.status_code == 520:
        return {"status": "error",
                "message": "Выбранные товары не найдены в системе\nНужно оставить только найденные"}
    if resp.status_code == 500:
        return {"status": "error", "message": "Внутренняя ошибка на сервере"}
    if resp.status_code in (400, 404):
        return {"status": "error", "message": "Ошибка доступа к серверу"}
    if resp.status_code == 403:
        return {"status": "error", "message": "Доступ запрещён"}
    if resp.status_code != 200:
        return {"status": "error",
                "message": f"Не удалось сформировать счёт. Код: {resp.status_code}"}

    
    tmp_zip = tempfile.NamedTemporaryFile(delete=False)
    tmp_zip.write(resp.content)
    tmp_zip.close()

    file_urls: Dict[str, str] = {}
    file_paths: Dict[str, str] = {}
    try:
        with ZipFile(tmp_zip.name) as zf:
            for name in zf.namelist():
                if not name.lower().endswith(".pdf"):
                    continue
                uid = str(uuid.uuid4())
                pdf_path = f"/tmp/{uid}.pdf"
                with open(pdf_path, "wb") as f:
                    f.write(zf.read(name))
                if name.lower().startswith("invoice"):
                    file_urls["invoice"] = f"/v3/api/download_file/{uid}"
                    file_paths["invoice"] = pdf_path
                elif name.lower().startswith("offer"):
                    file_urls["offer"] = f"/v3/api/download_file/{uid}"
                    file_paths["offer"] = pdf_path
    finally:
        os.unlink(tmp_zip.name)

    order_number = None
    if "offer" in file_paths:
        order_number = extract_order_number_from_pdf(file_paths["offer"])
    if order_number:
        if "invoice" in file_paths:
            file_urls["invoice_filename"] = f"invoice_{order_number}.pdf"
        if "offer" in file_paths:
            file_urls["offer_filename"] = f"offer_{order_number}.pdf"

    return {
        "status": "ok",
        "message": "Счёт и оферта сформированы!",
        "file_urls": file_urls
    }





@app.get("/v3/api/download_file/{file_id}")
def download_file(file_id: str, filename: str = None):
    path = f"/tmp/{file_id}.pdf"
    if not os.path.exists(path):
        return Response(status_code=404, content="Файл не найден")
    download_filename = filename or os.path.basename(path)
    return FileResponse(path, media_type="application/pdf", filename=download_filename)





@app.get("/v3/api/products_suggest")
def products_suggest(q: str, limit: int = 12, mode: Optional[str] = None):
    q = (q or "").strip()
    if not q:
        return {"items": []}
    ql = q.lower()
    matches: List[Tuple[int, Dict[str, str]]] = []
    for it in DOCS_ITEMS:
        score = 0
        if ql in it["article_lc"]:
            score += 2
            if mode == "article":
                score += 1
        if ql in it["name_lc"]:
            score += 1
            if mode == "name":
                score += 1
        if score > 0:
            matches.append((score, it))
    matches.sort(key=lambda t: (-t[0], t[1]["article_lc"]))
    out = []
    seen = set()
    for _, it in matches:
        k = it["article_lc"]
        if k in seen:
            continue
        seen.add(k)
        out.append({"article": it["article"], "name": it["name"]})
        if len(out) >= max(1, min(50, int(limit))):
            break
    return {"items": out}


@app.get("/v3/api/product_by_article")
def product_by_article(article: str):
    if not article:
        return JSONResponse({"status": "error", "message": "article is empty"}, status_code=400)
    art_norm = convert_cyrillic_to_latin(article).strip().lower()
    it = DOCS_BY_ARTICLE.get(art_norm)
    if not it:
        return JSONResponse({"status": "not_found"}, status_code=404)
    return {"status": "ok", "article": it["article"], "name": it["name"]}


@app.get("/v3/api/product_by_name")
def product_by_name(name: str, limit: int = 5):
    if not name:
        return JSONResponse({"status": "error", "message": "name is empty"}, status_code=400)
    ql = name.strip().lower()
    hits = []
    for it in DOCS_ITEMS:
        if ql == it["name_lc"]:
            hits = [it]
            break
        if ql in it["name_lc"]:
            hits.append(it)
    if not hits:
        return JSONResponse({"status": "not_found"}, status_code=404)
    return {"status": "ok",
            "items": [{"article": it["article"], "name": it["name"]} for it in hits[:max(1, min(25, int(limit)))]]}





@app.get("/v3/api/")
def read_root():
    return {"message": "Bitrix Widget API is running"}





@app.post("/v3/api/widget")
async def get_widget(request: Request):
    form_data = await request.form()
    o = form_data.get("PLACEMENT_OPTIONS", "{}")
    try:
        d = json.loads(o)
    except:
        d = {}
    s = json.dumps(d, ensure_ascii=False)
    html_content = f"""
<!DOCTYPE html>
<html lang="ru">
<head>
    <meta charset="UTF-8" />
    <title>Bitrix Widget</title>
    <style>
        body {{
            font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;
            background: transparent;
            margin: 0;
            padding: 0;
        }}
        .tabs {{ display: flex; gap: 8px; margin-bottom: 12px; border-bottom: 1px solid #e5e7eb; }}
        .tab-btn {{
          background: #f3f4f6; color: #374151; border: 1px solid #e5e7eb; border-bottom: none;
          padding: 8px 12px; border-radius: 8px 8px 0 0; cursor: pointer;
        }}
        .tab-btn.active {{ background: #fff; color: #111827; font-weight: 600; }}
        .tab-pane {{ display: none; }}
        .tab-pane.active {{ display: block; }}
        
        .stats-grid {{ display: grid; grid-template-columns: repeat(3, minmax(140px, 1fr)); gap: 12px; margin-top: 8px; }}
        .stat-card {{ background: #f8fafc; border: 1px solid #e5e7eb; padding: 10px; border-radius: 8px; }}
        .stat-val {{ font-size: 1.4rem; font-weight: 700; color: #0f172a; }}
        .stat-cap {{ color: #64748b; font-size: 0.88rem; }}
        
        #errorsList {{ font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace;
          font-size: 12px; white-space: pre-wrap; border: 1px solid #e5e7eb; border-radius: 8px; padding: 8px; background: #fff; }}
        .error-line {{ border-bottom: 1px dashed #e5e7eb; padding: 6px 0; }}
        .error-line:last-child {{ border-bottom: none; }}
        .error-ts {{ color: #64748b; }}
        .error-svc {{ color: #7c3aed; font-weight: 600; }}
        .widget-container {{
            width: 90%;
            margin: 20px auto;
            padding: 20px;
            border: 1px solid #e0e0e0;
            border-radius: 12px;
            background: #fff;
            overflow-x: auto; 
        }}
        h3 {{
            margin-top: 0;
            font-size: 1.4rem;
            color: #333;
        }}
        button {{
            background-color: #4a90e2;
            color: #fff;
            padding: 10px 16px;
            border: none;
            border-radius: 8px;
            margin-top: 15px;
            font-size: 1rem;
            cursor: pointer;
            transition: background-color 0.3s ease;
        }}
        button:hover {{
            background-color: #3b7dc4;
        }}
        #statusInfo {{
            margin-top: 15px;
            font-weight: bold;
            color: #b36d00;
        }}
        #parsedLLM {{
            margin-top: 15px;
            font-size: 0.95rem;
            color: #c00;
            white-space: pre-wrap;
        }}
        #tableWrapper {{
            width: 100%;
            margin-top: 10px;
            border: 1px solid #ccc;
            border-radius: 8px;
            overflow-x: visible;
        }}
        #productsTable {{
            border-collapse: collapse;
            width: 100%;
            table-layout: fixed;
            table-layout: auto;   
        }}
        #productsTable thead {{
            background-color: #f0f0f0;
        }}
        #productsTable th, #productsTable td {{
            border: 1px solid #ccc;
            padding: 8px;
            text-align: left;
            vertical-align: top;
            overflow-wrap: anywhere;
        }}
#innBlock {{
            margin-top: 10px;
            display: none;
            border: 1px solid #cceeff;
            padding: 12px;
            border-radius: 8px;
            background-color: #f8fcff;
        }}
        #innBlock label {{
            font-weight: 600;
            display: inline-block;
            margin-right: 8px;
        }}
        #innInput {{
            padding: 8px;
            width: 220px;
            font-size: 1rem;
            border: 1px solid #ccc;
            border-radius: 4px;
        }}
        #createInvoiceBtn {{
            margin-left: 10px;
            background-color: #2eb82e;
            color: #fff;
            padding: 8px 16px;
            border: none;
            border-radius: 8px;
            cursor: pointer;
        }}
        #createInvoiceBtn:hover {{
            background-color: #28a428;
        }}
        #finishBlock {{
            margin-top: 20px;
            display: none;
            font-size: 1.1rem;
            color: #2c6700;
            font-weight: bold;
        }}
        #resetBtn {{
            display: inline-block;
            margin-top: 20px;
            background-color: #777;
            color: #fff;
            padding: 8px 16px;
            border: none;
            border-radius: 8px;
            cursor: pointer;
        }}
        #resetBtn:hover {{
            background-color: #555;
        }}
.cell-input {{
            width: 100%;
            box-sizing: border-box;
            padding: 6px 8px;
            border: 1px solid #ccc;
            border-radius: 6px;
            font-size: 0.95rem;
        }}
        .cell-input:focus {{
            outline: none;
            border-color: #4a90e2;
            box-shadow: 0 0 0 3px rgba(74,144,226,0.15);
        }}
        .suggest-box {{
            position: absolute;
            left: 0;
            right: auto;
            z-index: 999;
            min-width: 360px;
            width: max(100%, 440px);
            border: 1px solid #e3e7ee;
            background: #fff;
            max-width: 640px;
            border-radius: 10px;
            margin-top: 4px;
            max-height: 260px;
            overflow-y: auto;
            box-shadow: 0 8px 24px rgba(0,0,0,0.08);
        }}
        .suggest-item {{
            padding: 8px 10px;
            display: grid;
            grid-template-columns: 160px 1fr;
            gap: 12px;
            align-items: center;
            cursor: pointer;
        }}
        .suggest-item:hover {{
            background: #f5f7fb;
        }}
        .suggest-item .s-art {{
            font-weight: 600;
            font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace;
        }}
        .suggest-item .s-name {{
            color: #222;
        }}
        .cell-wrapper {{
            position: relative;
        }}
        .recognized-badge {{
            display: inline-block;
            padding: 2px 6px;
            border-radius: 6px;
            background: #f1f5ff;
            color: #2a3a6e;
            font-size: 0.85rem;
        }}

        .qty-input {{
            width: 100%;
            box-sizing: border-box;
            padding: 6px 8px;
        }}
#addRowBlock {{
            display: none;
            margin-top: 14px;
            border: 1px dashed #cbd5e1;
            background: #fafcff;
            border-radius: 8px;
            padding: 10px;
        }}
        #addRowBlock h4 {{
            margin: 0 0 8px 0;
            font-size: 1.05rem;
            color: #334155;
        }}
        .add-form {{
            display: grid;
            grid-template-columns: 220px 120px auto;
            gap: 8px;
            align-items: center;
        }}
        .add-form .muted {{
            color: #6b7280;
            font-size: 0.9rem;
            padding-left: 8px;
        }}
    </style>
    <script src="https://api.bitrix24.com/api/v1/dev/"></script>
    <script>
        const PLACEMENT_OPTIONS = {s};

        let lastTaskId = null;
        let fetchedProducts = [];
        const POLL_INTERVAL_MS = 2000;
        const POLL_TIMEOUT_MS = {TASK_TIMEOUT_SECONDS * 1000};
        const REQUEST_TIMEOUT_MS = 30000;
        const POLL_REQUEST_TIMEOUT_MS = 15000;

        async function fetchWithTimeout(url, options={{}}, timeoutMs=REQUEST_TIMEOUT_MS) {{
            const controller = new AbortController();
            const timer = setTimeout(() => controller.abort(), timeoutMs);
            try {{
                return await fetch(url, {{ ...options, signal: controller.signal }});
            }} finally {{
                clearTimeout(timer);
            }}
        }}

        function showError(msg) {{
            document.getElementById("parsedLLM").textContent = msg;
            document.getElementById("statusInfo").textContent = "";
        }}
        function showInfo(msg) {{
            document.getElementById("statusInfo").textContent = msg;
            document.getElementById("parsedLLM").textContent = "";
        }}

        function blobToBase64(blob) {{
          return new Promise((resolve, reject) => {{
            const reader = new FileReader();
            reader.onloadend = () => {{
              const dataUrl = reader.result;
              resolve(dataUrl.split(',')[1]);
            }};
            reader.onerror = reject;
            reader.readAsDataURL(blob);
          }});
        }}

        function finishUI(msg, fileUrls) {{
          document.getElementById("getMailBtn").style.display = "none";
          document.getElementById("tableWrapper").style.display = "none";
          document.getElementById("innBlock").style.display   = "none";
          document.getElementById("statusInfo").textContent   = "";
          document.getElementById("parsedLLM").textContent    = "";
          document.getElementById("addRowBlock").style.display = "none";

          const fb = document.getElementById("finishBlock");
          fb.style.display = "block";
          fb.textContent   = msg;

          if (!fileUrls || typeof fileUrls !== "object") return;

          const filesToAttach = [];
          const fetches = Object.entries(fileUrls).filter(([key]) => !key.endsWith('_filename')).map(([key, url]) => {{
              const link = document.createElement("a");
              const customFilename = fileUrls[key + '_filename'];
              link.href = customFilename ? 
                          url + "?filename=" + encodeURIComponent(customFilename) : 
                          url;
              link.target      = "_blank";
              link.download    = customFilename || (key + ".pdf");
              link.textContent = (key === "invoice") ? "Скачать счёт (PDF)" : "Скачать оферту (PDF)";
              link.style.cssText = "display:block;margin-top:12px;font-weight:bold";
              fb.appendChild(link);
              const fetchUrl = customFilename ? url + "?filename=" + encodeURIComponent(customFilename) : url;
              return fetch(fetchUrl)
                .then(r => r.blob())
                .then(blobToBase64)
                .then(b64 => {{
                    filesToAttach.push([customFilename || (key + '.pdf'), b64]);
                }});
          }});

          Promise.all(fetches).then(() => {{
              const dealId = Number(PLACEMENT_OPTIONS.ID || 0);
              if (!dealId) {{
                  console.error("PLACEMENT_OPTIONS.ID пуст");
                  return;
              }}
              BX24.callMethod('crm.timeline.comment.add', {{
                  fields: {{
                      ENTITY_ID : dealId,
                      ENTITY_TYPE: 'deal',
                      COMMENT   : 'Счёт и оферта прикреплены автоматически',
                      FILES     : filesToAttach
                  }}
              }}, res => {{
                  if (res.error()) {{
                      console.error("Ошибка таймлайна:", res.error(), res.error_description);
                  }} else {{
                      console.log("Комментарий добавлен, ID:", res.data());
                  }}
              }});
          }});
        }}

        function resetUI() {{
            document.getElementById("getMailBtn").style.display = "inline-block";
            document.getElementById("statusInfo").textContent = "";
            document.getElementById("parsedLLM").textContent = "";
            document.getElementById("tableWrapper").style.display = "none";
            document.getElementById("innBlock").style.display = "none";
            document.getElementById("finishBlock").style.display = "none";
            document.getElementById("addRowBlock").style.display = "none";
            document.getElementById("manualArticleInput").value = "";
            document.getElementById("manualQtyInput").value = "1";
            document.getElementById("addRowMsg").textContent = "";

            lastTaskId = null;
            fetchedProducts = [];
        }}

        function safeValue(val, fallback) {{
            if (val === null || val === undefined) {{
                return fallback;
            }}
            const lower = String(val).toLowerCase().trim();
            if (
                lower === "" ||
                lower.includes("undefined") ||
                lower.includes("error") ||
                lower.includes("no match")
            ) {{
                return fallback;
            }}
            return val;
        }}

        function cleanupArticle(article) {{
            return article; 
        }}

        function escapeHtml(str) {{
          return String(str).replace(/[&<>"']/g, m => ({{"&":"&amp;","<":"&lt;",">":"&gt;","\\"":"&quot;","'":"&#39;"}}[m]));
        }}
        function syncTableToState() {{
            const rows = document.querySelectorAll('#productsTable tbody tr');
            rows.forEach((tr) => {{
                const cb = tr.querySelector('input.select-product');
                const idx = parseInt(cb?.dataset.index, 10);
                if (!Number.isInteger(idx) || idx < 0 || idx >= fetchedProducts.length) return;

                const nameInput = tr.querySelector(".name-input");
                const artInput  = tr.querySelector(".article-input");
                const qtyInput  = tr.querySelector(".qty-input");

                const curName = (nameInput?.value || "").trim();
                const curArt  = (artInput?.value  || "").trim();
                const curQtyRaw = (qtyInput?.value || "1").trim();
                let qv = Number(curQtyRaw.replace(",", "."));
                if (!Number.isFinite(qv) || qv < 0) qv = 1;

                fetchedProducts[idx].name = curName || fetchedProducts[idx].name || "";
                fetchedProducts[idx].article = curArt || fetchedProducts[idx].article || "";
                fetchedProducts[idx].quantity = qv;
                fetchedProducts[idx]._selected = !!(cb && cb.checked);
            }});
        }}

        function showProductsTable(products) {{
        
            const countBox = document.getElementById("productsCount");
            if (countBox) {{
                countBox.style.display = "block";
                countBox.textContent = `Всего позиций: ${{products.length}}`;
              }}

            const wrapper = document.getElementById("tableWrapper");
            wrapper.style.display = "block";

            const table = document.getElementById("productsTable");
            table.innerHTML = `
                <thead>
                    <tr>
                        <th>#</th>
                        <th>Вкл</th>
                        <th>Распозн. название</th>
                        <th>Название (по каталогу)</th>
                        <th>Кол-во</th>
                        <th>Артикул</th>
                    </tr>
                </thead>
                <tbody></tbody>`;

            const tbody = table.querySelector("tbody");
            products.forEach((p, index) => {{
                const recName = safeValue(p.recognized_name || p.raw_name || p.name, "—");
                let name      = safeValue(p.name, "—");
                let qty       = Number(safeValue(p.quantity, 1));
                let article   = safeValue(p.article, "ANN");
                article = cleanupArticle(article);

                const checkedAttr = (p._selected === false) ? "" : "checked";
                const tr = document.createElement("tr");
                tr.innerHTML = `
                    <td style="width:40px;text-align:center;">${{index + 1}}</td>
                    <td style="width:54px"><input type="checkbox" class="select-product" data-index="${{index}}" ${{checkedAttr}} /></td>
                    <td><span class="recognized-badge">${{escapeHtml(recName)}}</span></td>
                    <td>
                      <div class="cell-wrapper">
                        <input type="text" class="cell-input name-input" data-index="${{index}}" value="${{escapeHtml(name)}}"/>
                      </div>
                    </td>
                    <td style="width:110px">
                      <input type="number" min="0" step="1" class="qty-input" data-index="${{index}}" value="${{qty}}" />
                    </td>
                    <td>
                      <div class="cell-wrapper">
                        <input type="text" class="cell-input article-input" data-index="${{index}}" value="${{escapeHtml(article)}}"/>
                      </div>
                    </td>`;
                tbody.appendChild(tr);
            }});

            document.querySelectorAll(".name-input").forEach(inp => attachAutocomplete(inp, "name"));
            document.querySelectorAll(".article-input").forEach(inp => attachAutocomplete(inp, "article"));

            document.getElementById("innBlock").style.display = "block";
            document.getElementById("addRowBlock").style.display = "block";
        }}
        function attachAutocomplete(inputEl, mode) {{
          const holder = inputEl.parentElement;
          const box = document.createElement("div");
          box.className = "suggest-box";
          box.style.display = "none";
          holder.appendChild(box);

          let reqCounter = 0;

          async function doSuggest() {{
            const q = inputEl.value.trim();
            if (q.length < 2) {{
              box.style.display = "none";
              box.innerHTML = "";
              return;
            }}
            const ticket = ++reqCounter;
            try {{
              const r = await fetch(`/v3/api/products_suggest?q=${{encodeURIComponent(q)}}&mode=${{encodeURIComponent(mode)}}&limit=12`);
              const j = await r.json();
              if (ticket !== reqCounter) return;
              const items = (j && j.items) || [];
              if (!items.length) {{
                box.style.display = "none";
                box.innerHTML = "";
                return;
              }}
              box.innerHTML = "";
              items.forEach(it => {{
                const row = document.createElement("div");
                row.className = "suggest-item";
                row.innerHTML = `<div class="s-art">${{escapeHtml(it.article)}}</div><div class="s-name">${{escapeHtml(it.name)}}</div>`;
                row.addEventListener("mousedown", (ev) => {{
                  ev.preventDefault();
                  const idx = parseInt(inputEl.dataset.index, 10);
                  if (Number.isInteger(idx) && idx >= 0 && idx < fetchedProducts.length) {{
                    fetchedProducts[idx].article = it.article;
                    fetchedProducts[idx].name = it.name;
                    const tr = inputEl.closest("tr");
                    const nameInput = tr.querySelector(".name-input");
                    const artInput  = tr.querySelector(".article-input");
                    if (nameInput) nameInput.value = it.name;
                    if (artInput)  artInput.value  = it.article;
                  }}
                  box.style.display = "none";
                }});
                box.appendChild(row);
              }});
              box.style.display = "block";
            }} catch(e) {{
              box.style.display = "none";
              box.innerHTML = "";
            }}
          }}

          inputEl.addEventListener("input", doSuggest);
          inputEl.addEventListener("focus", doSuggest);
          inputEl.addEventListener("blur", () => setTimeout(() => {{ box.style.display = "none"; }}, 150));

          inputEl.addEventListener("keydown", async (e) => {{
            if (e.key === "Enter") {{
              e.preventDefault();
              const val = inputEl.value.trim();
              const idx = parseInt(inputEl.dataset.index, 10);
              try {{
                if (mode === "article") {{
                  const r = await fetch(`/v3/api/product_by_article?article=${{encodeURIComponent(val)}}`);
                  if (r.ok) {{
                    const j = await r.json();
                    if (Number.isInteger(idx) && idx >= 0 && idx < fetchedProducts.length) {{
                      fetchedProducts[idx].article = j.article;
                      fetchedProducts[idx].name = j.name;
                    }}
                  }}
                }} else {{
                  const r = await fetch(`/v3/api/product_by_name?name=${{encodeURIComponent(val)}}&limit=1`);
                  if (r.ok) {{
                    const j = await r.json();
                    const it = j.items && j.items[0];
                    if (it && Number.isInteger(idx) && idx >= 0 && idx < fetchedProducts.length) {{
                      fetchedProducts[idx].article = it.article;
                      fetchedProducts[idx].name = it.name;
                    }}
                  }}
                }}
                const tr = inputEl.closest("tr");
                const nameInput = tr.querySelector(".name-input");
                const artInput  = tr.querySelector(".article-input");
                if (nameInput) nameInput.value = fetchedProducts[idx].name || "";
                if (artInput)  artInput.value  = fetchedProducts[idx].article || "";
              }} catch(err) {{}}
            }}
          }});
        }}

        function attachAutocompleteStandalone(inputEl, mode, onPick) {{
          const holder = inputEl.parentElement || inputEl;
          const box = document.createElement("div");
          box.className = "suggest-box";
          box.style.display = "none";
          holder.appendChild(box);

          let reqCounter = 0;

          async function doSuggest() {{
            const q = inputEl.value.trim();
            if (q.length < 2) {{
              box.style.display = "none";
              box.innerHTML = "";
              return;
            }}
            const ticket = ++reqCounter;
            try {{
              const r = await fetch(`/v3/api/products_suggest?q=${{encodeURIComponent(q)}}&mode=${{encodeURIComponent(mode)}}&limit=12`);
              const j = await r.json();
              if (ticket !== reqCounter) return;
              const items = (j && j.items) || [];
              if (!items.length) {{
                box.style.display = "none";
                box.innerHTML = "";
                return;
              }}
              box.innerHTML = "";
              items.forEach(it => {{
                const row = document.createElement("div");
                row.className = "suggest-item";
                row.innerHTML = `<div class="s-art">${{escapeHtml(it.article)}}</div><div class="s-name">${{escapeHtml(it.name)}}</div>`;
                row.addEventListener("mousedown", (ev) => {{
                  ev.preventDefault();
                  onPick(it);
                  box.style.display = "none";
                }});
                box.appendChild(row);
              }});
              box.style.display = "block";
            }} catch(e) {{
              box.style.display = "none";
              box.innerHTML = "";
            }}
          }}

          inputEl.addEventListener("input", () => {{
            delete inputEl.dataset.name;
            doSuggest();
          }});
          inputEl.addEventListener("focus", doSuggest);
          inputEl.addEventListener("blur", () => setTimeout(() => {{ box.style.display = "none"; }}, 150));
          inputEl.addEventListener("keydown", (e) => {{
            if (e.key === "Enter") {{
              e.preventDefault();
              const first = box.querySelector(".suggest-item");
              if (first) {{
                first.dispatchEvent(new MouseEvent("mousedown"));
              }} else {{
                box.style.display = "none";
              }}
            }}
          }});
        }}

        function autofillInnFromDeal() {{
            const dealId = PLACEMENT_OPTIONS.ID || "";
            if (!dealId) return;

            BX24.callMethod(
                'crm.deal.get',
                {{ id: dealId }},
                function(result) {{
                    if (result.error()) {{
                        console.warn('Ошибка при получении сделки:', result.error());
                        return;
                    }}

                    const companyId = result.data().COMPANY_ID;
                    if (!companyId) return;

                    BX24.callMethod(
                        'crm.company.get',
                        {{ id: companyId }},
                        function(result) {{
                            if (result.error()) {{
                                console.warn('Ошибка при получении компании:', result.error());
                                return;
                            }}

                            const company = result.data();
                            const rawInn = company.UF_CRM_INN;
                            const inn = String(rawInn || "").trim();

                            if (inn.match(/^\\d{{10,12}}$/)) {{
                                document.getElementById("innInput").value = inn;
                                console.log("✅ ИНН подставлен:", inn);
                            }} else {{
                                console.warn("⚠️ UF_CRM_4_IF_INN не прошло валидацию:", rawInn);
                            }}
                        }}
                    );
                }}
            );
        }}

        async function fetchIncomingEmail() {{
            const dealId = PLACEMENT_OPTIONS.ID || "";
            if (!dealId) {{
                showError("Не удалось определить ID сделки.");
                return;
            }}

            document.getElementById("getMailBtn").style.display = "none";
            showInfo("1/4 Проверяем файл в поле сделки…");

            BX24.callMethod("crm.deal.get", {{ id: dealId }}, function (dealResult) {{
                if (dealResult.error()) {{
                    showError("crm.deal.get: " + dealResult.error_description);
                    document.getElementById("getMailBtn").style.display = "inline-block";
                    return;
                }}
                const deal = dealResult.data();
                const raw   = deal.UF_CRM_;
                const items = [].concat(raw || []).filter(Boolean);
                const host  = BX24.getDomain();

                function extractFromFieldItem(item) {{
                    if (typeof item === "string" && /^https?:/i.test(item)) return item;

                    if (item && typeof item === "object") {{
                        const path =
                            item.downloadUrl || item.DOWNLOAD_URL ||
                            item.showUrl      || item.SHOW_URL ||
                            item.url          || item.URL ||
                            item.link         || item.LINK ||
                            "";
                        if (typeof path === "string" && path) {{
                            return /^https?:/i.test(path) ? path : `https://${{host}}${{path}}`;
                        }}
                        const idCandidate =
                            item.id ?? item.ID ?? item.fileId ?? item.FILE_ID ??
                            item.OBJECT_ID ?? item.AttachmentId ?? item.ATTACHMENT_ID ?? item.VALUE;
                        if (idCandidate != null) return String(idCandidate);
                    }}

                    if (typeof item === "string" && /^\\d+$/.test(item)) return item;
                    if (typeof item === "number" && Number.isFinite(item)) return String(item);

                    return null;
                }}

                const urlsOrIds = items.map(extractFromFieldItem).filter(Boolean);
                console.log("UF_CRM_1756144336 parsed:", urlsOrIds);

                const readyUrls = urlsOrIds.filter(u => /^https?:/i.test(u));
                if (readyUrls.length) {{
                    callLLM("(текст письма не нужен: файл из поля сделки)", readyUrls);
                    return;
                }}

                const ids = urlsOrIds.filter(u => /^\\d+$/.test(u)).map(Number);
                if (ids.length) {{
                    const idToUrl = fid => new Promise(resolve => {{
                        BX24.callMethod("disk.file.get", {{ id: fid }}, r1 => {{
                            if (!r1.error() && r1.data()?.DOWNLOAD_URL) {{
                                return resolve(r1.data().DOWNLOAD_URL);
                            }}
                            BX24.callMethod("disk.externalLink.add", {{ objectId: fid, type: "download" }}, r2 => {{
                                if (!r2.error() && r2.data()?.LINK) {{
                                    return resolve(r2.data().LINK);
                                }}
                                resolve(
                                  `https://${{host}}/bitrix/components/bitrix/crm.deal.show/show_file.php` +
                                  `?ownerId=${{dealId}}&fieldName=&fileId=${{fid}}`
                                );
                            }});
                        }});
                    }});

                    Promise.all(ids.map(idToUrl)).then(finalUrls => {{
                        const good = finalUrls.filter(Boolean);
                        if (good.length) {{
                            callLLM("(текст письма не нужен: файл из поля сделки)", good);
                        }} else {{
                            stepToEmails(deal);
                        }}
                    }});
                    return;
                }}

                stepToEmails(deal);

                function stepToEmails(deal) {{
                    const leadId    = deal.LEAD_ID;
                    const companyId = deal.COMPANY_ID;

                    function getDownloadUrls(files = []) {{
                        const tasks = files.map(f => new Promise(resolve => {{
                            if (f.id) {{
                                BX24.callMethod("disk.file.get", {{ id: f.id }}, r => {{
                                    resolve(r.error() ? null : r.data().DOWNLOAD_URL);
                                }});
                                return;
                            }}
                            const attachedId = f.ATTACHMENT_ID || f.ID;
                            if (!attachedId) return resolve(null);
                            BX24.callMethod("disk.attachedObject.get", {{ id: attachedId }}, r1 => {{
                                if (r1.error()) return resolve(null);
                                const fileId = r1.data().OBJECT_ID;
                                BX24.callMethod("disk.file.get", {{ id: fileId }}, r2 => {{
                                    resolve(r2.error() ? null : r2.data().DOWNLOAD_URL);
                                }});
                            }});
                        }}));
                        return Promise.all(tasks).then(a => a.filter(Boolean));
                    }}

                    function tryGetEmail(ownerType, ownerId, cb) {{
                        if (!ownerId) return cb(null);
                        BX24.callMethod(
                            "crm.activity.list",
                            {{
                                filter: {{
                                    BINDINGS: [{{ OWNER_TYPE_ID: ownerType, OWNER_ID: ownerId }}],
                                    TYPE_ID : 4
                                }},
                                order : {{ ID: "ASC" }},
                                select: ["ID","DESCRIPTION","FILES"]
                            }},
                            res => {{
                                const acts = res.data() || [];
                                if (acts.length) {{
                                    const email = acts[0];
                                    getDownloadUrls(email.FILES).then(urls => cb(email, urls));
                                }} else {{
                                    cb(null);
                                }}
                            }}
                        );
                    }}

                    tryGetEmail(2, dealId, (email, urls) => {{
                        if (email) return callLLM(email.DESCRIPTION || "(пусто)", urls);
                        tryGetEmail(1, leadId, (email, urls) => {{
                            if (email) return callLLM(email.DESCRIPTION || "(пусто)", urls);
                            tryGetEmail(4, companyId, (email, urls) => {{
                                if (email) return callLLM(email.DESCRIPTION || "(пусто)", urls);
                                showError("Входящее письмо не найдено ни в сделке, ни в компании.");
                                document.getElementById("getMailBtn").style.display = "inline-block";
                            }});
                        }});
                    }});
                }}
            }});
        }}

        async function callLLM(emailText, attachmentUrls=[]) {{
            try {{
                const r = await fetchWithTimeout("/v3/api/parse_email", {{
                    method: "POST",
                    headers: {{ "Content-Type": "application/json" }},
                    body: JSON.stringify({{ text: emailText, attachments: attachmentUrls }})
                }}, REQUEST_TIMEOUT_MS);

                if (!r.ok) {{
                    handleHttpError(r.status);
                    document.getElementById("getMailBtn").style.display = "inline-block";
                    return;
                }}

                const j = await r.json();
                if (j.status === "accepted") {{
                    lastTaskId = j.task_id;
                    pollResult(j.task_id);
                }} else {{
                    showError("Неизвестный ответ от сервера: " + JSON.stringify(j));
                    document.getElementById("getMailBtn").style.display = "inline-block";
                }}
            }} catch(e) {{
                showError("Ошибка при запросе на /parse_email: " + e);
                document.getElementById("getMailBtn").style.display = "inline-block";
            }}
        }}

        async function pollResult(id) {{
            const startedAt = Date.now();
            let lastStage = "";
            while (Date.now() - startedAt <= POLL_TIMEOUT_MS) {{
                await new Promise(r => setTimeout(r, POLL_INTERVAL_MS));
                try {{
                    const r = await fetchWithTimeout(
                        "/v3/api/parse_email_result?task_id=" + encodeURIComponent(id),
                        {{}},
                        POLL_REQUEST_TIMEOUT_MS
                    );
                    if (!r.ok) {{
                        handleHttpError(r.status);
                        document.getElementById("getMailBtn").style.display = "inline-block";
                        return;
                    }}
                    const j = await r.json();

                    if (j.status === "accepted") {{
                        showInfo("1/4 Задача поставлена в очередь…");
                        continue;
                    }}

                    if (j.status === "in_progress") {{
                        lastStage = j.stage || lastStage;
                        const elapsed = Number.isFinite(j.elapsed_seconds) ? ` (${{j.elapsed_seconds}} сек.)` : "";
                        if ((j.stage || "").startsWith("ai_chunk_")) {{
                            showInfo(`2/4 Распознаём товары ИИ: ${{j.stage}}${{elapsed}}`);
                        }} else {{
                            switch (j.stage) {{
                                case "ai":
                                    showInfo("2/4 Распознаём товары ИИ…" + elapsed);
                                    break;
                                case "lookup":
                                    showInfo("3/4 Ищем артикул и цену…" + elapsed);
                                    break;
                                default:
                                    showInfo("Обрабатываем…" + elapsed);
                            }}
                        }}
                        continue;
                    }}

                    if (j.status === "done") {{
                        showInfo("");
                        if (!j.result || !j.result.products) {{
                            showError("Нет данных (products пустой).");
                            document.getElementById("getMailBtn").style.display = "inline-block";
                            return;
                        }}
                        fetchedProducts = j.result.products;
                        fetchedProducts.forEach(p => {{
                            if (!p.recognized_name) p.recognized_name = p.raw_name || p.name || "";
                            if (typeof p._selected === "undefined") p._selected = true;
                        }});
                        const countEl = document.getElementById("productsCount");
                        if (countEl) {{
                          countEl.style.display = "block";
                          countEl.textContent = `Всего позиций: ${{fetchedProducts.length}}`;
                        }}
                        showProductsTable(fetchedProducts);
                        return;
                    }} else if (j.status === "error") {{
                        const details = j.stage ? ` Стадия: ${{j.stage}}.` : "";
                        showError("Ошибка обработки: " + (j.error || j.message || "неизвестная ошибка") + details);
                        document.getElementById("getMailBtn").style.display = "inline-block";
                        return;
                    }} else if (j.status === "not_found") {{
                        showError("Задача не найдена!");
                        document.getElementById("getMailBtn").style.display = "inline-block";
                        return;
                    }}
                }} catch(e) {{
                    showError("Ошибка при опросе сервера: " + (e.name === "AbortError" ? "сервер не ответил за отведённое время" : e));
                    document.getElementById("getMailBtn").style.display = "inline-block";
                    return;
                }}
            }}

            showError(`Превышено время ожидания распознавания. Последняя стадия: ${{lastStage || "неизвестно"}}.`);
            document.getElementById("getMailBtn").style.display = "inline-block";
        }}

        async function onCreateInvoice() {{
            const inn = document.getElementById("innInput").value.trim();
            if (!lastTaskId) {{
                showError("Нет task_id (данные о товарах не получены).");
                return;
            }}
            syncTableToState();

            const selected = [];
            const fullTable = [];

            const rows = document.querySelectorAll('#productsTable tbody tr');
            rows.forEach((tr) => {{
                const cb = tr.querySelector('input.select-product');
                const idx = parseInt(cb?.dataset.index, 10);

                const nameInput = tr.querySelector(".name-input");
                const artInput  = tr.querySelector(".article-input");
                const qtyInput  = tr.querySelector(".qty-input");

                const curName = nameInput ? nameInput.value.trim() : (fetchedProducts[idx]?.name || "");
                const curArt  = artInput  ? artInput.value.trim()  : (fetchedProducts[idx]?.article || "");
                const curQty  = qtyInput  ? Number(qtyInput.value) : Number(fetchedProducts[idx]?.quantity ?? 1);

                const qv = Number.isFinite(curQty) && curQty >= 0 ? curQty : 1;

                if (Number.isInteger(idx) && idx >= 0 && idx < fetchedProducts.length) {{
                    const base = fetchedProducts[idx];
                    fullTable.push({{
                        item_id: base?.item_id || "",
                        recognized_name: base?.recognized_name || base?.raw_name || "",
                        name: curName,
                        article: curArt,
                        quantity: qv,
                        price: base?.price
                    }});
                }}

                if (cb && cb.checked) {{
                    if (Number.isInteger(idx) && idx >= 0 && idx < fetchedProducts.length) {{
                        const copy = Object.assign({{}}, fetchedProducts[idx]);
                        copy.name = curName;
                        copy.article = curArt;
                        copy.quantity = qv;
                        selected.push(copy);
                    }}
                }}
            }});

            if (!selected.length) {{
                showError("Ни один товар не выбран для счёта.");
                return;
            }}

            document.getElementById("createInvoiceBtn").style.display = "none";
            showInfo("Счёт формируется, подождите...");

            try {{
                const body = {{
                    task_id: lastTaskId,
                    inn: inn,
                    deal_id: PLACEMENT_OPTIONS.ID || "",
                    selected_products: selected,
                    full_table: fullTable
                }};
                const r = await fetch("/v3/api/create_invoice", {{
                    method: "POST",
                    headers: {{ "Content-Type": "application/json" }},
                    body: JSON.stringify(body)
                }});

                if (!r.ok) {{
                    handleHttpError(r.status, "createInvoiceBtn");
                    return;
                }}

                const j = await r.json();
                if (j.status === "ok") {{
                    finishUI(j.message || "Чек успешно сформирован!", j.file_urls);
                }} else {{
                    showError("Ошибка: " + (j.message || "Неизвестная проблема"));
                    document.getElementById("createInvoiceBtn").style.display = "inline-block";
                }}
            }} catch(err) {{
                showError("Ошибка при формировании счёта: " + err);
                document.getElementById("createInvoiceBtn").style.display = "inline-block";
            }}
        }}

        function handleHttpError(status, btnId) {{
            let msg = "";
            switch (status) {{
                case 500:
                    msg = "Ошибка на сервере";
                    break;
                case 520:
                    msg = "Выбранные товары не найдены в системе и нужно выбрать только найденные";
                    break;
                case 400:
                case 404:
                    msg = "Ошибка доступа к серверу";
                    break;
                case 403:
                    msg = "Доступ запрещен";
                    break;
                default:
                    msg = "Неизвестная ошибка. Код: " + status;
            }}
            showError(msg);
            if (btnId) {{
                document.getElementById(btnId).style.display = "inline-block";
            }} else {{
                document.getElementById("getMailBtn").style.display = "inline-block";
            }}
        }}

        function onReset() {{
            resetUI();
        }}
        function genManualId() {{
            try {{ return "manual:" + crypto.randomUUID(); }}
            catch(e) {{ return "manual:" + Date.now().toString(36) + Math.random().toString(36).slice(2); }}
        }}

          async function addManualItem() {{
    const msgEl   = document.getElementById("addRowMsg");
    const artInput = document.getElementById("manualArticleInput");
    const qtyInput = document.getElementById("manualQtyInput");

    msgEl.textContent = "";

    const rawArt = (artInput.value || "").trim();
    let qty = Number((qtyInput.value || "1").replace(",", "."));
    if (!Number.isFinite(qty) || qty < 0) qty = 1;

    if (!rawArt) {{
      msgEl.textContent = "Введите артикул.";
      return;
    }}

    try {{
      syncTableToState();
      const pickedName = artInput.dataset.name || "";
      const item = {{
        item_id: (() => {{ try {{ return "manual:" + crypto.randomUUID(); }}
                          catch {{ return "manual:" + Date.now().toString(36) + Math.random().toString(36).slice(2); }} }})(),
        recognized_name: "[ручной ввод]",
        raw_name: pickedName || rawArt,
        name:     pickedName || rawArt,
        article:  rawArt,
        quantity: qty,
        price: 0,
        _selected: true
      }};

      fetchedProducts.push(item);
      showProductsTable(fetchedProducts);
      const cnt = document.getElementById("productsCount");
        if (cnt) {{
          cnt.style.display = "block";
          cnt.textContent = `Всего позиций: ${{fetchedProducts.length}}`;
        }}
      document.getElementById("productsCount").textContent = `Всего позиций: ${{fetchedProducts.length}}`;
      artInput.value = "";
      delete artInput.dataset.name;
      qtyInput.value = "1";

      msgEl.textContent = "Позиция добавлена.";
      setTimeout(() => {{ msgEl.textContent = ""; }}, 2000);
    }} catch (err) {{
      msgEl.textContent = "Ошибка при добавлении.";
    }}
  }}


        document.addEventListener("DOMContentLoaded", function() {{
            autofillInnFromDeal();
            document.getElementById("getMailBtn").addEventListener("click", fetchIncomingEmail);
            document.getElementById("createInvoiceBtn").addEventListener("click", onCreateInvoice);
            document.getElementById("resetBtn").addEventListener("click", onReset);

            document.getElementById("addRowBtn").addEventListener("click", addManualItem);
            document.getElementById("manualArticleInput").addEventListener("keydown", (e) => {{
                if (e.key === "Enter") addManualItem();
            }});
            document.getElementById("manualQtyInput").addEventListener("keydown", (e) => {{
                if (e.key === "Enter") addManualItem();
            }});
              const manualArtInput = document.getElementById("manualArticleInput");
              attachAutocompleteStandalone(manualArtInput, "article", (it) => {{
                manualArtInput.value = it.article;
                manualArtInput.dataset.name = it.name;
              }});
        }});

document.addEventListener("click", (e) => {{
    const btn = e.target.closest(".tab-btn");
    if (!btn) return;
    document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
    document.querySelectorAll(".tab-pane").forEach(p => p.classList.remove("active"));
    btn.classList.add("active");
    const tab = btn.dataset.tab;
    document.getElementById("tab-" + tab).classList.add("active");
    if (tab === "stats") loadStats();
    if (tab === "errors") refreshErrors();
  }});
  async function loadStats() {{
    try {{
      const r = await fetch("/v3/api/stats");
      const j = await r.json();
      const s = j.stats || {{}};
      const fmt = (x) => (x == null ? "—" : String(x));
      const pct = (x) => (typeof x === "number" ? (x*100).toFixed(1) + "%" : "—");
      document.getElementById("stTotal").textContent = fmt(s.recognized_total);
      document.getElementById("stErrors").textContent = fmt(s.errors_total);
      document.getElementById("stFinalized").textContent = fmt(s.finalized_total);
      document.getElementById("stAcc").textContent = pct(s.accuracy);

      const tbody = document.querySelector("#statsByArticle tbody");
      tbody.innerHTML = "";
      (s.by_article || []).forEach(row => {{
        const tr = document.createElement("tr");
        tr.innerHTML = `
          <td style="border:1px solid #e5e7eb; padding:6px;">${{escapeHtml(row.article || "")}}</td>
          <td style="border:1px solid #e5e7eb; padding:6px;">${{row.recognized ?? 0}}</td>
          <td style="border:1px solid #e5e7eb; padding:6px;">${{row.errors ?? 0}}</td>
          <td style="border:1px solid #e5e7eb; padding:6px;">${{
            (typeof row.recognized === "number" && row.recognized > 0)
              ? (((row.recognized - (row.errors||0)) / row.recognized) * 100).toFixed(1) + "%"
              : "—"
          }}</td>`;
        tbody.appendChild(tr);
      }});
    }} catch (e) {{}}
  }}
  document.addEventListener("DOMContentLoaded", () => {{
    document.getElementById("refreshStatsBtn").addEventListener("click", loadStats);
  }});
  let errorsTimer = null;
  function renderErrors(items) {{
    const box = document.getElementById("errorsList");
    if (!Array.isArray(items) || !items.length) {{
      box.textContent = "Пусто. Сегодня все вели себя прилично.";
      return;
    }}
    const parts = items.map(it => {{
      const ts = it.ts || "";
      const svc = it.service || "unknown";
      const msg = it.message || "";
      return `<div class="error-line"><span class="error-ts">[${{ts}}]</span> <span class="error-svc">${{svc}}</span>\n${{escapeHtml(msg)}}</div>`;
    }});
    box.innerHTML = parts.join("");
  }}
  async function refreshErrors() {{
    try {{
      const r = await fetch("/v3/api/errors?limit=200");
      const j = await r.json();
      renderErrors(j.items || []);
    }} catch (e) {{}}
  }}
  document.addEventListener("DOMContentLoaded", () => {{
    document.getElementById("refreshErrorsBtn").addEventListener("click", refreshErrors);
    const cb = document.getElementById("autoRefreshErrors");
    const tick = () => {{
      if (cb.checked) refreshErrors();
    }};
    errorsTimer = setInterval(tick, 5000);
  }});
    </script>
</head>
<body>
    <div class="widget-container">
    <div class="tabs">
  <button class="tab-btn active" data-tab="products">Товары</button>
  <button class="tab-btn" data-tab="stats">Статистика</button>
  <button class="tab-btn" data-tab="errors">Ошибки</button>
</div>
<div id="tab-products" class="tab-pane active">
        <h3>Получить входящее письмо</h3>
        <button id="getMailBtn">Загрузить письмо</button>

        <div id="statusInfo"></div>
        <div id="parsedLLM"></div>
        <div id="productsCount" style="display:none; margin-top:10px; font-weight:bold; color:#1e3a8a;">
            Всего позиций: 0
        </div>
<div id="addRowBlock">
            <h4>Добавить позицию вручную</h4>
            <div class="add-form">
                <input type="text" id="manualArticleInput" class="cell-input" placeholder="Артикул" />
                <input type="number" id="manualQtyInput" class="qty-input" min="0" step="1" value="1" />
                <div>
                    <button id="addRowBtn">Добавить</button>
                    <span id="addRowMsg" class="muted"></span>
                </div>
            </div>
        </div>
        
        

        <div id="tableWrapper" style="display:none;">
            <table id="productsTable"></table>
        </div>

        <div id="innBlock">
            <label>ИНН:</label>
            <input type="text" id="innInput" />
            <button id="createInvoiceBtn">Сформировать счёт</button>
        </div>

        <div id="finishBlock"></div>
        <button id="resetBtn">Начать заново</button>
        </div>
        <div id="tab-stats" class="tab-pane">
  <div class="stats-grid">
    <div class="stat-card"><div id="stTotal" class="stat-val">—</div><div class="stat-cap">Всего распознаваний</div></div>
    <div class="stat-card"><div id="stErrors" class="stat-val">—</div><div class="stat-cap">Ошибок</div></div>
      <div class="stat-card">
    <div id="stFinalized" class="stat-val">—</div>
    <div class="stat-cap">Финализировано (оба артикула есть)</div>
  </div>
    <div class="stat-card"><div id="stAcc" class="stat-val">—</div><div class="stat-cap">Точность</div></div>
  </div>
  <div style="margin-top: 10px;">
    <button id="refreshStatsBtn">Обновить</button>
  </div>
  <div style="margin-top: 10px; overflow-x:auto;">
    <table id="statsByArticle" style="border-collapse:collapse; width:100%;">
      <thead>
        <tr style="background:#f1f5f9;">
          <th style="border:1px solid #e5e7eb; padding:6px;">Артикул</th>
          <th style="border:1px solid #e5e7eb; padding:6px;">Распознаваний</th>
          <th style="border:1px solid #e5e7eb; padding:6px;">Ошибок</th>
          <th style="border:1px solid #e5e7eb; padding:6px;">Accuracy</th>
        </tr>
      </thead>
      <tbody></tbody>
    </table>
  </div>
</div>
<div id="tab-errors" class="tab-pane">
  <div style="display:flex; align-items:center; gap:10px; margin-bottom:8px;">
    <button id="refreshErrorsBtn">Обновить</button>
    <label style="display:flex; align-items:center; gap:6px;">
      <input type="checkbox" id="autoRefreshErrors" checked />
      автообновление
    </label>
  </div>
  <div id="errorsList"></div>
</div>
    </div>
</body>
</html>
    """
    return Response(
        content=html_content,
        media_type="text/html",
        headers={"X-Frame-Options": "ALLOWALL"},
    )



@app.post("/v3/api/parse_email")
async def parse_email(email_data: EmailRequest, background_tasks: BackgroundTasks):
    task_id = str(uuid.uuid4())
    _set_task(task_id, {"status": "accepted", "stage": "queued", "result": None})
    logger.debug("Attachment URLs: %s", email_data.attachments)

    async def runner():
        await parse_email_logic(task_id, email_data.text, email_data.attachments)

    background_tasks.add_task(runner)
    return {"task_id": task_id, "status": "accepted"}


def set_stage(task_id: str, stage: str) -> None:
    if task_id in tasks_storage:
        _set_task(task_id, {"stage": stage}, preserve_terminal=True)


from fastapi.encoders import jsonable_encoder


@app.get("/v3/api/parse_email_result")
def parse_email_result(task_id: str):
    entry = tasks_storage.get(task_id)
    if not entry:
        return JSONResponse({"status": "not_found"})
    _mark_task_timeout_if_needed(task_id)
    entry = tasks_storage.get(task_id)
    return JSONResponse(content=jsonable_encoder(entry))



if __name__ == "__main__":
    import uvicorn
    logger.info("Starting uvicorn on 0.0.0.0:8000...")
    uvicorn.run(app, host="0.0.0.0", port=8000)
