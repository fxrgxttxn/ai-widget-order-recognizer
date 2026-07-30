
import json
import os
import re
import sys
import pathlib
from dataclasses import dataclass, asdict
from typing import List, Dict, Optional, Tuple, Iterable
from collections import defaultdict, Counter
import threading

try:
    import numpy as np
    from numpy.lib.format import open_memmap
except Exception:
    raise RuntimeError("Need numpy. Install: pip install numpy")





system_prompt = (
    "Ты ранжировщик.Тебе нужно определить, какой товар имел в виду пользователь из представленных в списке основываясь на его размерах. Верни JSON {\"ranking\": [{\"idx\": int, \"score\": float}]}. "
    'DNXX – это обозначение, используемое в трубопроводной технике, которое указывает на номинальный диаметр трубы, равный примерно XX мм. Под "номинальным диаметром" понимается приблизительное значение внутреннего диаметра трубы, которое применяется для подбора фитингов, расчёта пропускной способности и других инженерных расчетов. Фактические размеры трубы могут незначительно отличаться в зависимости от ее стенки и используемого стандарта.'
    "Описания размеров состоят из двух частей name_type, где name - название свойства, а type - единицы измерения"
    "например size_in - \"size\" это размер, а \"in\" это inch, то есть дюйм"
    "\"Отвод под муфту\" - это \"Хомуты Муфтовые \""
    "Ты должен сравнивать товары по названию, категории, размерам и кодировкам и отдавать наиболее подходящий из них"
    "Часто, если есть внутри товара артикул, то его цифры значат размер, например XP219159 значит, что у товара есть размер 219x159"
    "mm - миллиметры"
    "in - дюймы"
    "Сравнивай по числам (DN/мм/дюймы/градусы) и смыслу названия. Никакого текста кроме JSON."
)


@dataclass
class ProductDoc:
    doc_id: str  
    article: str
    category: Optional[str] = None
    product_name: Optional[str] = None
    product_name_1c: Optional[str] = None
    keywords: Optional[List[str]] = None
    search_tags: Optional[List[str]] = None
    size_mm: Optional[float] = None
    size_in: Optional[float] = None
    du_mm: Optional[float] = None
    degree: Optional[int] = None
    seo_description: Optional[str] = None
    source_flags: Optional[List[str]] = None  






_re_spaces = re.compile(r"\s+")
_re_nonword = re.compile(r"[^0-9a-zA-Zа-яА-Я°\"\'/\\\-\*\+]+", flags=re.UNICODE)
_re_inch = re.compile(r'(\d+(?:[\.,]\d+)?)\s*(?:\"|inches|inch|дюйм(?:а|ов)?)', flags=re.IGNORECASE)

_re_inch_frac1 = re.compile(r'(\d+)\s*[- ]\s*(\d+)\s*/\s*(\d+)\s*(?:\"|inches|inch|дюйм(?:а|ов)?)', flags=re.IGNORECASE)
_re_inch_frac2 = re.compile(r'(\d+)\s*/\s*(\d+)\s*(?:\"|inches|inch|дюйм(?:а|ов)?)', flags=re.IGNORECASE)

_re_mm = re.compile(r'(\d+(?:[\.,]\d+)?)\s*мм', flags=re.IGNORECASE)
_re_du = re.compile(r'(?:du|dn)\s*[- ]?(\d+(?:[\.,]\d+)?)', flags=re.IGNORECASE)
_re_deg = re.compile(r'(\d{1,3})\s*(?:°|\*|deg|град)', flags=re.IGNORECASE)
_re_article = re.compile(r'\b[А-ЯA-Z]{1,4}\d{2,6}\b', flags=re.IGNORECASE)


def _to_float(x) -> Optional[float]:
    if x is None:
        return None
    if isinstance(x, (int, float)):
        return float(x)
    if isinstance(x, str):
        x = x.replace(',', '.').strip()
        try:
            return float(x)
        except Exception:
            return None
    return None


def norm_text(s: str) -> str:
    if not s:
        return ""
    s = s.lower()
    s = s.replace('ё', 'е')
    s = _re_nonword.sub(' ', s)
    s = _re_spaces.sub(' ', s).strip()
    return s


def tokenize(s: str) -> List[str]:
    return [t for t in norm_text(s).split(' ') if t]


def _inch_from_frac(whole: Optional[str], num: str, den: str) -> Optional[float]:
    try:
        num = float(num.replace(',', '.'))
        den = float(den.replace(',', '.'))
        base = float(whole) if whole is not None else 0.0
        return base + (num / den)
    except Exception:
        return None


def extract_units(s: str) -> Dict[str, List[float]]:
    out: Dict[str, List[float]] = {}
    if not s:
        return out
    
    for m in _re_inch_frac1.finditer(s):
        val = _inch_from_frac(m.group(1), m.group(2), m.group(3))
        if val is not None:
            out.setdefault('inch', []).append(val)
    for m in _re_inch_frac2.finditer(s):
        val = _inch_from_frac(None, m.group(1), m.group(2))
        if val is not None:
            out.setdefault('inch', []).append(val)
    
    for m in _re_inch.finditer(s):
        out.setdefault('inch', []).append(_to_float(m.group(1)))
    for m in _re_mm.finditer(s):
        out.setdefault('mm', []).append(_to_float(m.group(1)))
    for m in _re_du.finditer(s):
        out.setdefault('du', []).append(_to_float(m.group(1)))
    for m in _re_deg.finditer(s):
        out.setdefault('deg', []).append(_to_float(m.group(1)))
    return {k: [v for v in vals if v is not None] for k, vals in out.items()}


def inch_to_mm(x: float) -> float:
    return x * 25.4


def mm_close(a: float, b: float, tol: float = 1.5) -> bool:
    return abs(a - b) <= tol


def normalize_record_fields(rec: ProductDoc) -> None:
    
    text = " ".join(filter(None, [
        rec.product_name or "",
        rec.product_name_1c or "",
        " ".join(rec.keywords or []),
        rec.category or "",
        rec.seo_description or ""
    ]))
    units = extract_units(text)
    if rec.degree is None and units.get('deg'):
        try:
            rec.degree = int(round(units['deg'][0]))
        except Exception:
            pass
    if rec.size_in is None and units.get('inch'):
        rec.size_in = units['inch'][0]
    if rec.size_mm is None and units.get('mm'):
        rec.size_mm = units['mm'][0]
    if rec.du_mm is None and units.get('du'):
        rec.du_mm = units['du'][0]






def load_catalog_by_col4(path: str) -> Dict[str, ProductDoc]:
    with open(path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    out: Dict[str, ProductDoc] = {}
    for cat in data:
        category = cat.get('category')
        search_tags = cat.get('search_tags') or []
        for p in cat.get('products', []):
            art = str(p.get('article') or '').strip()
            if not art:
                continue
            rec = out.get(art) or ProductDoc(doc_id=art, article=art, source_flags=[])
            rec.category = rec.category or category
            rec.product_name = rec.product_name or p.get('product_name')
            rec.product_name_1c = rec.product_name_1c or p.get('product_name_1c')
            rec.keywords = list(sorted(set((rec.keywords or []) + [str(k) for k in (p.get('keywords') or []) if k])))
            rec.search_tags = list(sorted(set((rec.search_tags or []) + [str(t) for t in search_tags if t])))
            rec.seo_description = rec.seo_description or p.get('seo_description')  
            rec.size_mm = rec.size_mm or _to_float(p.get('size_mm'))
            rec.size_in = rec.size_in or _to_float(p.get('size_in'))
            rec.du_mm = rec.du_mm or _to_float(p.get('du_mm'))
            rec.source_flags.append('catalog_by_col4')
            normalize_record_fields(rec)
            out[art] = rec
    return out


def load_html_stub(path: str) -> Dict[str, ProductDoc]:
    
    return {}


def merge_sources(*dicts: Dict[str, ProductDoc]) -> Dict[str, ProductDoc]:
    merged: Dict[str, ProductDoc] = {}
    for d in dicts:
        for art, rec in d.items():
            if art not in merged:
                merged[art] = rec
            else:
                m = merged[art]
                m.category = m.category or rec.category
                m.product_name = m.product_name or rec.product_name
                m.product_name_1c = m.product_name_1c or rec.product_name_1c
                m.seo_description = m.seo_description or rec.seo_description
                m.size_mm = m.size_mm or rec.size_mm
                m.size_in = m.size_in or rec.size_in
                m.du_mm = m.du_mm or rec.du_mm
                m.degree = m.degree or rec.degree
                m.search_tags = list(sorted(set((m.search_tags or []) + (rec.search_tags or []))))
                m.keywords = list(sorted(set((m.keywords or []) + (rec.keywords or []))))
                m.source_flags = list(sorted(set((m.source_flags or []) + (rec.source_flags or []))))
    for rec in merged.values():
        normalize_record_fields(rec)
    return merged


class Embedder:
    """
    Локальные эмбеддеры по умолчанию; можно подставить любой HF id.
    """

    def __init__(self, name: str, batch_size: int = 8, max_seq_len: Optional[int] = None):
        self.name = name.lower()
        self.kind = "openai" if self.name.startswith("openai") else "local"
        self.batch_size = batch_size
        self.max_seq_len = max_seq_len
        if self.kind == "openai":
            from openai import OpenAI  
            self._client = OpenAI()
            self._openai_model = "text-embedding-3-small" if "small" in self.name else "text-embedding-3-large"
            self._model = None
        else:
            from sentence_transformers import SentenceTransformer  
            if self.name in ("bge-m3", "bge"):
                model_name = "BAAI/bge-m3"
            elif self.name in ("e5-base", "e5"):
                model_name = "intfloat/multilingual-e5-base"
            elif self.name in ("minilm", "sbert"):
                model_name = "sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2"
            elif self.name in ("jina-v3", "jina"):
                model_name = "jinaai/jina-embeddings-v3"
            elif self.name in ("Qwen", "qwen", "QWEN"):
                model_name = "Qwen/Qwen3-Embedding-0.6B"
            else:
                model_name = self.name
            cache_dir = os.environ.get("HF_CACHE_DIR", "/models_cache")
            
            print(f"[embedder] hf_id={model_name} cache={cache_dir}")
            self._model = SentenceTransformer(
                model_name,
                cache_folder=cache_dir,
                trust_remote_code=True
            )
            if self.max_seq_len is not None:
                try:
                    self._model.max_seq_length = self.max_seq_len
                except Exception:
                    pass

    def get_dim(self) -> int:
        if self.kind == "openai":
            return 1536 if "small" in self._openai_model else 3072
        else:
            return int(self._model.get_sentence_embedding_dimension())

    def _prefix_docs(self, texts: List[str]) -> List[str]:
        if self.kind == "openai":
            return texts
        name = self.name
        if any(k in name for k in ["e5", "bge"]):
            return [f"passage: {t}" for t in texts]
        return texts

    def _prefix_queries(self, texts: List[str]) -> List[str]:
        if self.kind == "openai":
            return texts
        name = self.name
        if any(k in name for k in ["e5", "bge"]):
            return [f"query: {t}" for t in texts]
        return texts

    def embed_docs(self, texts: List[str]) -> np.ndarray:
        texts = self._prefix_docs(texts)
        return self._encode(texts)

    def embed_queries(self, texts: List[str]) -> np.ndarray:
        texts = self._prefix_queries(texts)
        return self._encode(texts)

    def _encode(self, texts: List[str]) -> np.ndarray:
        if self.kind == "openai":
            out = []
            B = self.batch_size
            for i in range(0, len(texts), B):
                batch = texts[i:i + B]
                resp = self._client.embeddings.create(model=self._openai_model, input=batch)
                out.extend([d.embedding for d in resp.data])
            arr = np.array(out, dtype=np.float32)
        else:
            arr = self._model.encode(
                texts,
                normalize_embeddings=True,
                show_progress_bar=False,
                batch_size=self.batch_size,
                convert_to_numpy=True
            ).astype(np.float32)
        norms = np.linalg.norm(arr, axis=1, keepdims=True) + 1e-12
        return arr / norms






def chunk_text(text: str, max_chars: int = 800, overlap: int = 50) -> List[str]:
    if not text:
        return []
    text = text.strip()
    if len(text) <= max_chars:
        return [text]
    chunks = []
    start = 0
    n = len(text)
    while start < n:
        end = min(n, start + max_chars)
        chunks.append(text[start:end])
        if end == n:
            break
        start = max(0, end - overlap)
    return chunks


def build_full_text(rec: ProductDoc) -> str:
    parts = []
    
    if rec.article: parts.append(f"Артикул: {rec.article}")
    if rec.category: parts.append(f"Категория: {rec.category}")
    if rec.product_name: parts.append(f"Название: {rec.product_name}")
    if rec.product_name_1c: parts.append(f"Название 1С: {rec.product_name_1c}")
    if rec.keywords: parts.append("Ключевые слова: " + "; ".join(rec.keywords))
    if rec.search_tags: parts.append("Теги: " + "; ".join(rec.search_tags))
    nums = []
    if rec.du_mm is not None: nums.append(f"DN/DU {int(rec.du_mm)}")
    if rec.size_mm is not None: nums.append(f"{int(rec.size_mm)} мм")
    if rec.size_in is not None: nums.append(f'{rec.size_in}"')
    if rec.degree is not None: nums.append(f"{rec.degree}°")
    if nums: parts.append("Параметры: " + " | ".join(nums))
    if rec.seo_description: parts.append("Описание: " + rec.seo_description)
    return "\n".join(parts)






SYNS = {
    "колено": {"отвод", "elbow", "bend"},
    "отвод": {"колено", "elbow", "bend"},
    "тройник": {"tee", "t-tee", "tshape"},
    "муфта": {"соединение", "coupling", "соединитель"},
    "соединение": {"муфта", "coupling"},
    "переход": {"редуктор", "reducer", "редукция"},
    "редуктор": {"переход", "reducer"},
    "заглушка": {"cap", "plug", "endcap"},
    "фланец": {"flange"},
    "зажим": {"clamp"},
    "резьба": {"threaded", "резьбовой", "bsp", "npt"},
    "grooved": {"groove", "grooving", "грув", "грoув", "желобчатый", "жёлобчатый"},
    "оцинк": {"оц", "galv", "galvanized", "оцинкован"},
    "чугун": {"cast", "castiron", "ductile", "ductileiron"},
    "сталь": {"steel"},
}


def expand_tokens(toks: List[str]) -> List[str]:
    out = set(toks)
    for t in toks:
        base = t
        if base.startswith("оцинк"):
            out.update(SYNS["оцинк"])
        for k, vals in SYNS.items():
            if base == k or base in vals:
                out.add(k)
                out.update(vals)
    return list(out)






def build_inverted_index(records: Dict[str, ProductDoc]) -> Dict[str, List[str]]:
    inv = defaultdict(set)
    for art, rec in records.items():
        fields = [
            rec.category or "",
            rec.product_name or "",
            rec.product_name_1c or "",
            " ".join(rec.keywords or []),
            " ".join(rec.search_tags or []),
            rec.seo_description or "",
        ]
        for f in fields:
            ts = tokenize(f)
            ts = expand_tokens(ts)
            for tok in ts:
                if len(tok) >= 2:
                    inv[tok].add(art)
        for tok in [f"dn{int(rec.du_mm)}" if rec.du_mm else None,
                    f"{int(rec.size_mm)}mm" if rec.size_mm else None,
                    f'{str(rec.size_in).replace(".0", "")}"' if rec.size_in else None,
                    f'{rec.degree}deg' if rec.degree else None]:
            if tok:
                inv[tok].add(art)
    return {k: sorted(v) for k, v in inv.items()}






def save_jsonl(path: str, rows: Iterable[dict]) -> None:
    with open(path, 'w', encoding='utf-8') as f:
        for r in rows:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")






def build_index(
        out_dir: str,
        catalog_path: str,
        html_path: Optional[str],
        embedder_name: str = "e5-base",
        batch_size: int = 8,
        max_seq_len: Optional[int] = None,
        chunk_chars: int = 800,
        chunk_overlap: int = 50,
) -> None:
    pathlib.Path(out_dir).mkdir(parents=True, exist_ok=True)

    recs = merge_sources(
        load_catalog_by_col4(catalog_path) if catalog_path else {},
        load_html_stub(html_path) if html_path else {},
    )
    if not recs:
        print("Нет данных. Проверь путь к catalog_by_col4.json")
        return

    docs = []
    doc_texts = []
    articles_sorted = sorted(recs.keys())
    for art in articles_sorted:
        rec = recs[art]
        d = asdict(rec)
        txt = build_full_text(rec)
        d["full_text"] = txt
        docs.append(d)
        doc_texts.append(txt)
    save_jsonl(os.path.join(out_dir, "docs.jsonl"), docs)

    inv = build_inverted_index(recs)
    with open(os.path.join(out_dir, "inverted.json"), 'w', encoding='utf-8') as f:
        json.dump(inv, f, ensure_ascii=False, indent=2)

    all_chunks: List[str] = []
    chunk_doc_ranges: Dict[str, Tuple[int, int]] = {}
    for art, txt in zip(articles_sorted, doc_texts):
        start_idx = len(all_chunks)
        parts = chunk_text(txt, max_chars=chunk_chars, overlap=chunk_overlap)
        if not parts:
            parts = [txt]
        all_chunks.extend(parts)
        end_idx = len(all_chunks)
        chunk_doc_ranges[art] = (start_idx, end_idx)

    emb = Embedder(embedder_name, batch_size=batch_size, max_seq_len=max_seq_len)
    dim = emb.get_dim()
    N = len(all_chunks)
    mmap_path = os.path.join(out_dir, "embeddings.npy")
    embs_mm = open_memmap(mmap_path, mode="w+", dtype="float32", shape=(N, dim))

    B = batch_size
    for i in range(0, N, B):
        vecs = emb.embed_docs(all_chunks[i:i + B])
        embs_mm[i:i + len(vecs), :] = vecs
        if (i // B) % 50 == 0:
            print(f"embed {i}/{N}")

    del embs_mm

    with open(os.path.join(out_dir, "ranges.json"), "w", encoding="utf-8") as f:
        json.dump(chunk_doc_ranges, f, ensure_ascii=False, indent=2)

    with open(os.path.join(out_dir, "meta.json"), "w", encoding="utf-8") as f:
        json.dump({
            "backend": "numpy",
            "embedder": embedder_name,
            "num_docs": len(docs),
            "num_chunks": N,
            "dim": dim,
            "batch_size": batch_size,
            "max_seq_len": max_seq_len,
            "chunk_chars": chunk_chars,
            "chunk_overlap": chunk_overlap
        }, f, ensure_ascii=False, indent=2)

    print(f"Готово. Документов: {len(docs)}. Чанков: {N}. Эмбеддер: {embedder_name}. Индекс: {out_dir}")






def load_index(out_dir: str):
    docs_path = os.path.join(out_dir, "docs.jsonl")
    inv_path = os.path.join(out_dir, "inverted.json")
    emb_path = os.path.join(out_dir, "embeddings.npy")
    meta_path = os.path.join(out_dir, "meta.json")
    ranges_path = os.path.join(out_dir, "ranges.json")

    if not (os.path.exists(docs_path) and os.path.exists(inv_path) and os.path.exists(emb_path) and os.path.exists(
            meta_path) and os.path.exists(ranges_path)):
        raise RuntimeError("Индекс неполный. Пересобери через меню 'build'.")

    docs = []
    with open(docs_path, 'r', encoding='utf-8') as f:
        for line in f:
            docs.append(json.loads(line))
    id2doc = {d['article']: d for d in docs}

    with open(inv_path, 'r', encoding='utf-8') as f:
        inverted = json.load(f)

    embs = np.load(emb_path, mmap_mode='r').astype(np.float32)
    with open(meta_path, 'r', encoding='utf-8') as f:
        meta = json.load(f)

    with open(ranges_path, 'r', encoding='utf-8') as f:
        ranges = json.load(f)

    return id2doc, inverted, embs, meta, ranges, docs






def lexical_candidates(q: str, inverted: Dict[str, List[str]], limit: int = 1200) -> List[str]:
    toks = tokenize(q)
    toks = expand_tokens(toks)
    units = extract_units(q)
    if 'du' in units:
        toks.extend([f"dn{int(x)}" for x in units['du'] if x is not None])
    if 'mm' in units:
        toks.extend([f"{int(x)}mm" for x in units['mm'] if x is not None])
    if 'inch' in units:
        toks.extend([f'{str(x).replace(".0", "")}"' for x in units['inch'] if x is not None])
    if 'deg' in units:
        toks.extend([f"{int(x)}deg" for x in units['deg'] if x is not None])

    cand_sets = [set(inverted.get(t, [])) for t in set(toks) if t in inverted]
    if not cand_sets:
        return []
    cand = set.union(*cand_sets)
    if len(cand) > limit:
        cnt = Counter()
        for t in set(toks):
            for a in inverted.get(t, []):
                cnt[a] += 1
        cand = set([a for a, _ in cnt.most_common(limit)])
    return list(cand)


def fuzzy_score(a: str, b: str) -> float:
    try:
        from rapidfuzz import fuzz  
        return fuzz.token_set_ratio(a, b) / 100.0
    except Exception:
        ta, tb = set(tokenize(a)), set(tokenize(b))
        if not ta or not tb:
            return 0.0
        return len(ta & tb) / len(ta | tb)


def numbers_overlap_score(q_units: Dict[str, List[float]], rec: ProductDoc) -> float:
    s = 0.0
    if rec.du_mm and q_units.get('du'):
        if int(rec.du_mm) in [int(x) for x in q_units['du']]:
            s += 0.6
    if rec.size_mm and q_units.get('mm'):
        if any(mm_close(rec.size_mm, x) for x in q_units['mm']):
            s += 0.45
    if rec.size_in and q_units.get('mm'):
        if any(mm_close(inch_to_mm(rec.size_in), x) for x in q_units['mm']):
            s += 0.45
    if rec.size_mm and q_units.get('inch'):
        if any(mm_close(rec.size_mm, inch_to_mm(x)) for x in q_units['inch']):
            s += 0.45
    if rec.size_in and q_units.get('inch'):
        if any(abs(rec.size_in - x) <= 0.05 for x in q_units['inch']):
            s += 0.45
    if rec.degree and q_units.get('deg'):
        if int(rec.degree) in [int(x) for x in q_units['deg']]:
            s += 0.3
    return min(s, 1.0)






_RERANK_CACHE: Dict[Tuple[str, Tuple[Optional[str], ...]], List[dict]] = {}


def _short(s: Optional[str], n: int = 96) -> str:
    if not s:
        return ""
    s = str(s).strip()
    return s[:n]


def _sig(d: dict) -> str:
    
    parts = [
        _short(d.get("category")),
        _short(d.get("product_name") or d.get("product_name_1c")),
        f"DN{int(d['du_mm'])}" if d.get("du_mm") else "",
        f"{int(d['size_mm'])}mm" if d.get("size_mm") else "",
        f'{str(d["size_in"]).replace(".0", "")}"' if d.get("size_in") else "",
        f"{int(d['degree'])}deg" if d.get("degree") else "",
    ]
    return " | ".join([p for p in parts if p])


from openai import OpenAI

client = OpenAI(api_key="", base_url="")


def rerank_with_deepseek(
        query: str,
        candidates: List[dict],
        topk: int = 5,
        model: str = "g4",
        api_key: Optional[str] = "",
        base_url: str = "",
        timeout: int = 20
) -> Optional[List[dict]]:
    print("Я вызывался")
    try:
        from openai import OpenAI  

    except Exception as e:
        print("Нет либы")
        return None

    api_key = api_key or os.environ.get("DEEPSEEK_API_KEY")
    if not api_key:
        print("Нет ключа")
        return None

    
    items = []
    for i, d in enumerate(candidates[:MAX_LLM_CANDIDATES]):
        items.append({
            "idx": i,
            "article": d.get("article"),
            "sig": _sig(d),  
        })

    
    cache_key = (query.strip().lower(), tuple(x["article"] for x in items))
    if cache_key in _RERANK_CACHE:
        return _RERANK_CACHE[cache_key][:topk]

    system = (
        "Ты ранжировщик.Тебе нужно определить, какой товар имел в виду пользователь из представленных в списке основываясь на его размерах. Верни JSON {\"ranking\": [{\"idx\": int, \"score\": float}]}. "
        'DNXX – это обозначение, используемое в трубопроводной технике, которое указывает на номинальный диаметр трубы, равный примерно XX мм. Под "номинальным диаметром" понимается приблизительное значение внутреннего диаметра трубы, которое применяется для подбора фитингов, расчёта пропускной способности и других инженерных расчетов. Фактические размеры трубы могут незначительно отличаться в зависимости от ее стенки и используемого стандарта.'
        "Описания размеров состоят из двух частей name_type, где name - название свойства, а type - единицы измерения"
        "например size_in - \"size\" это размер, а \"in\" это inch, то есть дюйм"
        "\"Отвод под муфту\" - это \"Хомуты Муфтовые \""
        "Ты должен сравнивать товары по названию, категории, размерам и кодировкам и отдавать наиболее подходящий из них"
        "Часто, если есть внутри товара артикул, то его цифры значат размер, например XP219159 значит, что у товара есть размер 219x159"
        "mm - миллиметры"
        "in - дюймы"
        "Сравнивай по числам (DN/мм/дюймы/градусы) и смыслу названия. Никакого текста кроме JSON."
    )
    user_payload = {"query": _short(query, 160), "candidates": items}

    
    try:
        resp = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": system},
                {"role": "user", "content": json.dumps(user_payload, ensure_ascii=False)},
            ],
            temperature=1,
            response_format={"type": "json_object"},

        )
        content = resp.choices[0].message.content
        obj = json.loads(content)
        ranking = obj.get("ranking", [])
        print(ranking)
    except Exception as e:
        print("Насрал", e)
        return None

    if not isinstance(ranking, list):
        print("Не список")
        return None

    idx2doc = {i: d for i, d in enumerate(candidates[:MAX_LLM_CANDIDATES])}
    scored = []
    for r in ranking:
        try:
            i = int(r.get("idx"))
            sc = float(r.get("score", 0.0))
        except Exception as e:
            print("Насрал в ранкинге", e)
            continue
        if i in idx2doc:
            scored.append((sc, idx2doc[i]))

    if not scored:
        print("Нет скора")
        return None

    scored.sort(key=lambda x: -x[0])
    ordered = [d for _, d in scored[:max(1, topk)]]
    _RERANK_CACHE[cache_key] = ordered
    return ordered






def search_one(
        query: str,
        out_dir: str = "index_gx",
        topk: int = 10,
        candidate_cap_docs: int = 800,
        embedder_name_fallback: str = "e5-base",
) -> List[dict]:
    id2doc, inverted, embs, meta, ranges, docs = load_index(out_dir)

    arts_in_q = {m.group(0).upper() for m in _re_article.finditer(query)}
    if arts_in_q:
        hits = []
        for art in arts_in_q:
            d = id2doc.get(art)
            if d:
                hits.append({
                    "article": art,
                    "score": 1.0,
                    "why": "exact article in query",
                    "product_name": d.get("product_name"),
                    "product_name_1c": d.get("product_name_1c"),
                    "category": d.get("category"),
                    "keywords": d.get("keywords"),
                    "search_tags": d.get("search_tags"),
                    "du_mm": d.get("du_mm"),
                    "size_mm": d.get("size_mm"),
                    "size_in": d.get("size_in"),
                    "degree": d.get("degree"),
                    "full_text": d.get("full_text"),
                })
        if hits:
            return hits[:topk]

    cand_articles = lexical_candidates(query, inverted, limit=candidate_cap_docs)
    if not cand_articles:
        cand_articles = list(id2doc.keys())

    emb_name = meta.get("embedder", embedder_name_fallback)

    
    _get_cached = globals().get("_get_embedder_cached")
    _state = globals().get("SERVE_STATE")
    if callable(_get_cached) and isinstance(_state, dict) and _state.get("loaded"):
        emb = _get_cached(emb_name)
    else:
        emb = Embedder(emb_name)

    q_emb = emb.embed_queries([query])[0]
    cand_chunk_indices: List[int] = []
    article_to_range = ranges
    for art in cand_articles:
        start, end = article_to_range.get(art, (None, None))
        if start is None:
            continue
        cand_chunk_indices.extend(range(int(start), int(end)))

    if not cand_chunk_indices:
        return []

    mat = np.array(embs[cand_chunk_indices, :], dtype=np.float32, copy=False)
    sims = mat @ q_emb

    Kc = max(200, topk * 50)
    if Kc < len(cand_chunk_indices):
        idx_top = np.argpartition(-sims, Kc)[:Kc]
    else:
        idx_top = np.arange(len(sims))

    rev_list = []
    for j in idx_top:
        global_chunk = cand_chunk_indices[j]
        rev_list.append(global_chunk)

    if not hasattr(search_one, "_range_cache") or search_one._range_cache_dir != out_dir:
        lst = []
        for art, (s, e) in article_to_range.items():
            lst.append((int(s), int(e), art))
        lst.sort()
        search_one._range_cache = lst
        search_one._range_cache_dir = out_dir

    def owner_article(ch_idx: int) -> Optional[str]:
        lst = search_one._range_cache
        lo, hi = 0, len(lst) - 1
        while lo <= hi:
            mid = (lo + hi) // 2
            s, e, art = lst[mid]
            if ch_idx < s:
                hi = mid - 1
            elif ch_idx >= e:
                lo = mid + 1
            else:
                return art
        return None

    doc_scores: Dict[str, List[float]] = defaultdict(list)
    for j in idx_top:
        glob_idx = cand_chunk_indices[j]
        art = owner_article(glob_idx)
        if art:
            doc_scores[art].append(float(sims[j]))

    agg: Dict[str, float] = {}
    for art, vals in doc_scores.items():
        vals.sort(reverse=True)
        top1 = vals[0]
        mean_top3 = float(np.mean(vals[:3])) if len(vals) >= 3 else top1
        agg[art] = 0.7 * top1 + 0.3 * mean_top3

    q_units = extract_units(query)
    scored_docs = []
    for art, vscore in agg.items():
        d = id2doc.get(art, {})
        key_text = " ".join(filter(None, [
            d.get("category") or "",
            d.get("product_name") or "",
            d.get("product_name_1c") or "",
            " ".join(d.get("keywords") or []),
            " ".join(d.get("search_tags") or []),
            d.get("full_text") or "",
        ]))
        fz = fuzzy_score(query, key_text)
        num = numbers_overlap_score(q_units,
                                    ProductDoc(**{k: d.get(k) for k in ProductDoc.__dataclass_fields__.keys()}))
        score = 0.60 * vscore + 0.20 * fz + 0.20 * num
        scored_docs.append((score, d))

    scored_docs.sort(key=lambda x: -x[0])
    pre_docs = [d for _, d in scored_docs[:topk]]

    
    reranked = rerank_with_deepseek(query, pre_docs, topk=topk)
    final_docs = reranked if reranked else pre_docs[:topk]

    results = []
    for d in final_docs:
        results.append({
            "article": d.get("article"),
            "name": d.get("product_name") or d.get("product_name_1c"),
            "category": d.get("category"),
            "du_mm": d.get("du_mm"),
            "size_mm": d.get("size_mm"),
            "size_in": d.get("size_in"),
            "degree": d.get("degree"),
            "why": "llm rerank" if reranked else "hybrid rank",
        })
    return results






import asyncio

try:
    from fastapi import FastAPI, Body, HTTPException
    from pydantic import BaseModel, Field
except Exception:
    FastAPI = None
    BaseModel = object  
    Field = lambda default=None, **kwargs: default  
    HTTPException = Exception  


EXTERNAL_API_KEY = os.environ.get("EXTERNAL_API_KEY", "")
GX_INDEX_DIR = os.environ.get("GX_INDEX_DIR", "index_gx")
DEFAULT_TOPK = int(os.environ.get("RAG_TOPK", "1"))
USE_LLM_RERANK = os.environ.get("USE_LLM_RERANK", "1")


GATE_MIN_SCORE = float(os.environ.get("GATE_MIN_SCORE", "0.62"))  
GATE_DELTA = float(os.environ.get("GATE_DELTA", "0.18"))  
MAX_LLM_CANDIDATES = int(os.environ.get("MAX_LLM_CANDIDATES", "8"))  

SERVE_STATE = {
    "loaded": False,
    "id2doc": None,
    "inverted": None,
    "embs": None,
    "meta": None,
    "ranges": None,
    "docs": None,
    "embedder_cache": {},
    "embedder_locks": {},  
}


def _hf_id_for(name: str) -> str:
    n = (name or "").lower()
    return {
        "bge": "BAAI/bge-m3",
        "bge-m3": "BAAI/bge-m3",
        "e5": "intfloat/multilingual-e5-base",
        "e5-base": "intfloat/multilingual-e5-base",
        "minilm": "sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2",
        "sbert": "sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2",
        "jina": "jinaai/jina-embeddings-v3",
        "jina-v3": "jinaai/jina-embeddings-v3",
        "Qwen": "Qwen/Qwen3-Embedding-0.6B"
    }.get(n, name)


def _warmup_hf_model(hf_id: str, cache_dir: str) -> None:
    try:
        from huggingface_hub import snapshot_download  
    except Exception:
        return
    try:
        local_dir = os.path.join(cache_dir, hf_id.replace("/", "--"))
        snapshot_download(
            repo_id=hf_id,
            local_dir=local_dir,
            local_dir_use_symlinks=False,
            resume_download=True,
            max_workers=int(os.environ.get("HF_DOWNLOAD_WORKERS", "6")),
            token=os.environ.get("HUGGINGFACE_HUB_TOKEN") or None,
        )
        print(f"[warmup] ok: {hf_id} -> {local_dir}")
    except Exception as e:
        print(f"[warmup] skipped: {hf_id}: {e}")


def _ensure_loaded():
    if SERVE_STATE["loaded"]:
        return
    id2doc, inverted, embs, meta, ranges, docs = load_index(GX_INDEX_DIR)
    SERVE_STATE.update({
        "loaded": True,
        "id2doc": id2doc,
        "inverted": inverted,
        "embs": embs,
        "meta": meta,
        "ranges": ranges,
        "docs": docs,
    })
    
    emb_name = (meta.get("embedder") or "e5-base").lower()
    hf_id = _hf_id_for(emb_name)
    cache_dir = os.environ.get("HF_CACHE_DIR", "/models_cache")
    _warmup_hf_model(hf_id, cache_dir)
    _ = _get_embedder_cached(emb_name)


def _get_embedder_cached(name: str) -> Embedder:
    """
    Лениво инициализируем эмбеддер под замком, чтобы не было параллельных загрузок.
    """
    cache = SERVE_STATE["embedder_cache"]
    if name in cache:
        return cache[name]
    locks = SERVE_STATE["embedder_locks"]
    lock = locks.setdefault(name, threading.Lock())
    with lock:
        if name not in cache:
            cache[name] = Embedder(name)
        return cache[name]


def search_one_cached(query: str, topk: int = DEFAULT_TOPK, candidate_cap_docs: int = 800) -> List[dict]:
    _ensure_loaded()
    id2doc = SERVE_STATE["id2doc"]
    inverted = SERVE_STATE["inverted"]
    embs = SERVE_STATE["embs"]
    meta = SERVE_STATE["meta"]
    ranges = SERVE_STATE["ranges"]

    arts_in_q = {m.group(0).upper() for m in _re_article.finditer(query)}
    if arts_in_q:
        hits = []
        for art in arts_in_q:
            d = id2doc.get(art)
            if d:
                hits.append({
                    "article": art,
                    "score": 1.0,
                    "why": "exact article in query",
                    "name": d.get("product_name") or d.get("product_name_1c"),
                    "category": d.get("category"),
                    "du_mm": d.get("du_mm"),
                    "size_mm": d.get("size_mm"),
                    "size_in": d.get("size_in"),
                    "degree": d.get("degree"),
                })
        if hits:
            return hits[:topk]

    cand_articles = lexical_candidates(query, inverted, limit=candidate_cap_docs)
    if not cand_articles:
        cand_articles = list(id2doc.keys())

    emb_name = meta.get("embedder", "e5-base")
    q_emb = _get_embedder_cached(emb_name).embed_queries([query])[0]

    cand_chunk_indices: List[int] = []
    cand_chunk_owner: List[str] = []
    for art in cand_articles:
        start, end = ranges.get(art, (None, None))
        if start is None:
            continue
        cand_chunk_indices.extend(range(int(start), int(end)))
        cand_chunk_owner.extend([art] * (int(end) - int(start)))

    if not cand_chunk_indices:
        return []

    mat = np.array(embs[cand_chunk_indices, :], dtype=np.float32, copy=False)
    sims = mat @ q_emb

    Kc = max(200, topk * 50)
    if Kc < len(cand_chunk_indices):
        idx_top = np.argpartition(-sims, Kc)[:Kc]
    else:
        idx_top = np.arange(len(sims))

    doc_scores: Dict[str, List[float]] = defaultdict(list)
    for j in idx_top:
        art = cand_chunk_owner[int(j)]
        doc_scores[art].append(float(sims[j]))

    agg: Dict[str, float] = {}
    for art, vals in doc_scores.items():
        vals.sort(reverse=True)
        top1 = vals[0]
        mean_top3 = float(np.mean(vals[:3])) if len(vals) >= 3 else top1
        agg[art] = 0.7 * top1 + 0.3 * mean_top3

    q_units = extract_units(query)
    scored_docs = []
    for art, vscore in agg.items():
        d = id2doc.get(art, {})
        key_text = " ".join(filter(None, [
            d.get("category") or "",
            d.get("product_name") or "",
            d.get("product_name_1c") or "",
            " ".join(d.get("keywords") or []),
            " ".join(d.get("search_tags") or []),
            d.get("full_text") or "",
        ]))
        num = numbers_overlap_score(q_units,
                                    ProductDoc(**{k: d.get(k) for k in ProductDoc.__dataclass_fields__.keys()}))
        fz = fuzzy_score(query, key_text)
        score = 0.60 * vscore + 0.20 * fz + 0.20 * num
        payload = {
            "article": d.get("article"),
            "name": d.get("product_name") or d.get("product_name_1c"),
            "category": d.get("category"),
            "du_mm": d.get("du_mm"),
            "size_mm": d.get("size_mm"),
            "size_in": d.get("size_in"),
            "degree": d.get("degree"),
            "score": float(score),
            "why": "hybrid rank",
        }
        scored_docs.append((score, payload))

    scored_docs.sort(key=lambda x: -x[0])

    
    if len(scored_docs) >= 2:
        best_score = scored_docs[0][0]
        second_score = scored_docs[1][0]
        if best_score >= GATE_MIN_SCORE and (best_score - second_score) >= GATE_DELTA:
            return [scored_docs[0][1]][:topk]

    pre_docs = [p for _, p in scored_docs[:max(30, topk * 3)]]
    final_docs = pre_docs[:topk]

    if USE_LLM_RERANK == "1":
        
        light = []
        for p in pre_docs[:MAX_LLM_CANDIDATES]:
            full = SERVE_STATE["id2doc"].get(p["article"], {})
            light.append({
                "article": full.get("article"),
                "product_name": full.get("product_name"),
                "product_name_1c": full.get("product_name_1c"),
                "category": full.get("category"),
                "du_mm": full.get("du_mm"),
                "size_mm": full.get("size_mm"),
                "size_in": full.get("size_in"),
                "degree": full.get("degree"),
            })
        rr = rerank_with_deepseek(query, light, topk=topk)
        if rr:
            final_docs = []
            for d in rr:
                full = SERVE_STATE["id2doc"].get(d["article"], {})
                final_docs.append({
                    "article": full.get("article"),
                    "name": full.get("product_name") or full.get("product_name_1c"),
                    "category": full.get("category"),
                    "du_mm": full.get("du_mm"),
                    "size_mm": full.get("size_mm"),
                    "size_in": full.get("size_in"),
                    "degree": full.get("degree"),
                    "score": 1.0,
                    "why": "llm rerank",
                })

    return final_docs





if FastAPI is not None:

    class SearchIn(BaseModel):
        query: Optional[str] = Field(default=None, description="Текст запроса, название товара")
        name: Optional[str] = Field(default=None, description="Альтернативное поле для названия товара")
        key: Optional[str] = Field(default=None, description="API ключ")
        topk: Optional[int] = Field(default=1, description="Сколько результатов вернуть в 'top'")


    class BatchItem(BaseModel):
        name: str
        quantity: Optional[float] = Field(default=None)


    class BatchIn(BaseModel):
        items: List[BatchItem]
        key: Optional[str] = None
        topk: Optional[int] = 1


    import logging, os

    try:
        import httpx
    except Exception:
        httpx = None

    COLLECTOR_URL = os.environ.get("COLLECTOR_URL", "http://collector_data:8070")


    class CollectorHTTPHandler(logging.Handler):
        def __init__(self, collector_url: str, service: str):
            super().__init__(level=logging.ERROR)
            self.url = f"{collector_url}/v3/log/error"
            self.service = service

        def emit(self, record: logging.LogRecord) -> None:
            if httpx is None:
                return
            payload = {
                "service": self.service,
                "message": f"{record.levelname} {record.name}: {record.getMessage()}",
                "context": {"logger": record.name},
                "stack": logging.Formatter().formatException(record.exc_info) if record.exc_info else None
            }
            try:
                httpx.post(self.url, json=payload, timeout=2)
            except Exception:
                pass


    logging.getLogger().addHandler(CollectorHTTPHandler(COLLECTOR_URL, "rag"))


    app = FastAPI(title="GX Mini-RAG Search Service", version="1.0.1")


    @app.get("/health")
    async def health():
        try:
            _ensure_loaded()
            return {"ok": True, "index_dir": GX_INDEX_DIR, "num_docs": len(SERVE_STATE["id2doc"] or {})}
        except Exception as e:
            return {"ok": False, "error": str(e)}


    def _api_key_ok(k: Optional[str]) -> bool:
        if os.environ.get("DISABLE_AUTH", "0") == "1":
            return True
        return bool(k) and k == EXTERNAL_API_KEY


    @app.post("/search")
    async def search_endpoint(payload: SearchIn = Body(...)):
        if not _api_key_ok(payload.key):
            raise HTTPException(status_code=403, detail="forbidden")

        query = (payload.query or payload.name or "").strip()
        if not query:
            found = {"article": "No match"}
            return {
                "ok": True,
                "result": f"Найденный товар: {json.dumps(found, ensure_ascii=False)}",
                "top": [],
                "llm_instruction": system_prompt
            }

        
        req_topk = 10
        try:
            hits = await asyncio.to_thread(
                search_one,
                query,
                topk=max(1, req_topk)
            )
        except Exception as e:
            print(e)
            raise HTTPException(status_code=500, detail=f"search_failed: {e}")

        if not hits:
            found = {"article": "No match"}
        else:
            best = hits[0]
            found = {
                "article": best.get("article") or "No match",
                "name": best.get("name"),
                "category": best.get("category"),
                "score": best.get("score"),
                "why": best.get("why"),
            }
        print(payload, found)
        return {
            "ok": True,
            "result": f"Найденный товар: {json.dumps(found, ensure_ascii=False)}",
            "top": hits,
            "llm_instruction": system_prompt
        }


    @app.post("/search_batch")
    async def search_batch(payload: BatchIn = Body(...)):
        if not _api_key_ok(payload.key):
            raise HTTPException(status_code=403, detail="forbidden")
        items = payload.items or []
        req_topk = int(payload.topk or 1)

        async def one(item: BatchItem):
            q = (item.name or "").strip()
            if not q:
                found = {"article": "No match"}
                return {
                    "name": item.name,
                    "quantity": item.quantity,
                    "result": f"Найденный товар: {json.dumps(found, ensure_ascii=False)}",
                    "top": [],
                }
            hits = await asyncio.to_thread(search_one_cached, q, topk=max(1, req_topk))
            if not hits:
                found = {"article": "No match"}
            else:
                best = hits[0]
                found = {
                    "article": best.get("article") or "No match",
                    "name": best.get("name"),
                    "category": best.get("category"),
                    "score": best.get("score"),
                    "why": best.get("why"),
                }
            return {
                "name": item.name,
                "quantity": item.quantity,
                "result": f"Найденный товар: {json.dumps(found, ensure_ascii=False)}",
                "top": hits,
            }

        results = await asyncio.gather(*[one(it) for it in items])
        return {"ok": True, "items": results}

else:
    app = None






def main_server():
    if app is None:
        print("FastAPI не установлен. Установите: pip install fastapi uvicorn pydantic")
        sys.exit(1)
    host = os.environ.get("HOST", "0.0.0.0")
    port = int(os.environ.get("PORT", "8052"))
    reload = os.environ.get("RELOAD", "0") == "1"
    try:
        import uvicorn
    except Exception:
        print("Нет uvicorn. Установите: pip install uvicorn")
        sys.exit(1)
    
    try:
        _ensure_loaded()
    except Exception as e:
        print(f"[FATAL] Не удалось загрузить индекс ({GX_INDEX_DIR}): {e}")
        sys.exit(1)
    print(f"Стартую API на {host}:{port}. INDEX={GX_INDEX_DIR}.")
    config = uvicorn.Config(
        app,
        host=host,
        port=port,
        reload=reload,
        http="h11",  
        h11_max_incomplete_event_size=128 * 1024 * 1024  
    )
    server = uvicorn.Server(config)
    server.run()






def input_nonempty(prompt: str) -> str:
    while True:
        s = input(prompt).strip()
        if s:
            return s


def cmd_build():
    print("\n=== Сборка индекса ===")
    out_dir = input_nonempty("Папка для индекса (например index_gx): ")
    catalog = input_nonempty("Путь к catalog_by_col4.json: ")
    html = input("Путь к HTML (необязательно, Enter чтобы пропустить): ").strip() or None
    embedder = input("Эмбеддер [e5-base|bge-m3|minilm|jina-v3|<HF id>] (по умолчанию e5-base): ").strip() or "e5-base"
    try:
        chunk_chars = int(input("Размер чанка в символах (по умолчанию 800): ").strip() or "800")
        chunk_overlap = int(input("Перекрытие чанков (по умолчанию 50): ").strip() or "50")
        batch = int(input("Batch size эмбеддера (по умолчанию 8): ").strip() or "8")
    except Exception:
        print("Некорректный ввод чисел, берём дефолты.")
        chunk_chars, chunk_overlap, batch = 800, 50, 8

    build_index(
        out_dir=out_dir,
        catalog_path=catalog,
        html_path=html,
        embedder_name=embedder,
        batch_size=batch,
        max_seq_len=None,
        chunk_chars=chunk_chars,
        chunk_overlap=chunk_overlap,
    )


def cmd_query():
    print("\n=== Поиск ===")
    out_dir = input_nonempty("Папка индекса: ")
    try:
        topk = int(input("Сколько результатов (topk, по умолчанию 10): ").strip() or "10")
    except Exception:
        topk = 10
    print("Вводи запросы. /exit чтобы выйти.")
    while True:
        q = input("> ").strip()
        if not q:
            continue
        if q.lower() in ("/exit", "exit", "quit"):
            break
        hits = search_one(q, out_dir=out_dir, topk=topk)
        print(json.dumps(hits, ensure_ascii=False, indent=2))


def main():
    print(
        "Мини-RAG по-честному: без categories_with_seo.json, без обрезаний, с чанками и LLM-реранком (если есть ключ).")
    while True:
        cmd = input("\nКоманда [build/query/exit]: ").strip().lower()
        if cmd in ("exit", "quit", "q"):
            print("Ну и ладно. Вырубаюсь.")
            break
        elif cmd == "build":
            try:
                cmd_build()
            except Exception as e:
                print(f"Сборка упала: {e}")
        elif cmd == "query":
            try:
                cmd_query()
            except Exception as e:
                print(f"Поиск упал: {e}")
        else:
            print("Не понимаю. Введи build, query или exit.")


if __name__ == "__main__":
    main_server()
