import os
import json
import time
import shutil
import threading
from typing import Any, Dict, List, Optional, Tuple

from fastapi import FastAPI, Body
from pydantic import BaseModel, Field


DATA_DIR = os.environ.get("COLLECTOR_DIR", "./collector_data/collector_data/")
os.makedirs(DATA_DIR, exist_ok=True)

EVENTS_PATH = os.path.join(DATA_DIR, "events.jsonl")
STATE_PATH  = os.path.join(DATA_DIR, "state.json")

_state_lock = threading.Lock()

def _utc_ts() -> str:

    return time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())

def _atomic_write(path: str, payload: dict) -> None:
    tmp = f"{path}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    shutil.move(tmp, path)

def _append_event(ev: dict) -> None:
    with open(EVENTS_PATH, "a", encoding="utf-8") as f:
        f.write(json.dumps(ev, ensure_ascii=False) + "\n")

def _load_state() -> dict:
    print(STATE_PATH)
    if not os.path.exists(STATE_PATH):
        return {"sessions": {}}
    try:
        with open(STATE_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        _append_event({"ts": _utc_ts(), "event":"error", "service":"collector",
                       "message": f"state_load_failed: {e}", "path": STATE_PATH})
        return {"sessions": {}}

def _save_state(st: dict) -> None:
    _atomic_write(STATE_PATH, st)

def _parse_order(item_id: str) -> Optional[int]:
    """
    Разбор индекса из формата {session_id}:{index}, где index — 0,1,2...
    """
    if ":" not in item_id:
        return None
    try:
        return int(item_id.split(":", 1)[1])
    except Exception:
        return None

def _ensure_session(st: dict, session_id: str) -> dict:
    sess = st["sessions"].get(session_id)
    if not sess:
        sess = {"items": [], "created_at": _utc_ts(), "updated_at": _utc_ts(), "last_full_table": None}
        st["sessions"][session_id] = sess
    return sess

def _upsert_item(sess: dict, item: dict) -> None:
    by_id = {x["item_id"]: i for i, x in enumerate(sess["items"])}
    if item["item_id"] in by_id:

        i = by_id[item["item_id"]]
        old = sess["items"][i]
        merged = {**old, **item}

        if item.get("event") == "recognized":
            merged["correct_answer"] = None
        merged["updated_at"] = _utc_ts()
        sess["items"][i] = merged
    else:

        item["created_at"] = _utc_ts()
        item["updated_at"] = _utc_ts()
        sess["items"].append(item)

    for x in sess["items"]:
        if x.get("order") is None:
            x["order"] = _parse_order(x["item_id"])
    sess["items"].sort(key=lambda d: (999999 if d.get("order") is None else int(d["order"]), d["item_id"]))





class ChosenSchema(BaseModel):
    article: Optional[str] = None
    name: Optional[str] = None
    category: Optional[str] = None
    price: Optional[Any] = None
    extra: Optional[Dict[str, Any]] = None

class RecognitionItem(BaseModel):
    item_id: str = Field(..., description="Стабильный id товара: '{task_id}:{index}'")
    order: Optional[int] = Field(None, description="Позиция в таблице. Если не указана, возьмём из item_id")
    user_query: str
    rag_candidates: List[Dict[str, Any]] = Field(default_factory=list)
    llm_instruction: Optional[str] = None
    chosen: ChosenSchema
    correct_answer: Optional[Dict[str, Any]] = None   
    meta: Optional[Dict[str, Any]] = None

class RecognitionBatchIn(BaseModel):
    session_id: str = Field(..., description="task_id из виджета/серверов")
    deal_id: Optional[str] = None
    items: List[RecognitionItem]

class FinalizeItem(BaseModel):
    item_id: str
    correct_answer: Optional[Dict[str, Any]] = None

class FinalizeIn(BaseModel):
    session_id: str
    items: List[FinalizeItem] = Field(default_factory=list, description="Вся таблица, по порядку")
    raw_table: Optional[List[Dict[str, Any]]] = Field(default=None, description="Снимок таблицы, как она была в UI")





app = FastAPI(title="Recognition Log Collector", version="1.0.0")

from typing import Optional, Dict, Any, List
from fastapi import Body

class ErrorLogIn(BaseModel):
    service: str = Field(..., description="server|collector|rag|other")
    message: str
    session_id: Optional[str] = None
    context: Optional[Dict[str, Any]] = None
    stack: Optional[str] = None

@app.post("/v3/log/error")
def log_error(payload: ErrorLogIn = Body(...)):
    ev = {"ts": _utc_ts(), "event": "error", **payload.model_dump()}
    _append_event(ev)
    return {"ok": True}

@app.get("/v3/log/errors")
def get_errors(limit: int = 200):
    out: List[Dict[str, Any]] = []
    try:
        with open(EVENTS_PATH, "r", encoding="utf-8") as f:
            lines = f.readlines()
        for line in reversed(lines):
            try:
                j = json.loads(line)
            except Exception:
                continue
            if j.get("event") == "error":
                out.append(j)
                if len(out) >= max(1, min(5000, int(limit))):
                    break
        out.reverse()
    except FileNotFoundError:
        pass
    return {"ok": True, "items": out}

def _norm_article(x) -> Optional[str]:
    if x is None:
        return None
    s = str(x).strip()
    return s.lower() or None

@app.get("/v3/stats/summary")
def stats_summary():
    with _state_lock:
        st = _load_state()
        sessions = st.get("sessions", {})

    total = 0                 
    errors = 0                
    comparable = 0            
    per: Dict[str, Dict[str, Any]] = {}

    for _, sess in sessions.items():
        for it in sess.get("items", []):
            total += 1
            chosen = it.get("chosen") or {}
            corr   = it.get("correct_answer") or {}

            ra = _norm_article(chosen.get("article"))
            ta = _norm_article((corr or {}).get("article")) if isinstance(corr, dict) else None

            if ra:
                d = per.setdefault(ra, {"article": ra, "recognized": 0, "errors": 0})
                d["recognized"] += 1

            if ra and ta:
                comparable += 1
                if ra != ta:
                    errors += 1
                    per[ra]["errors"] += 1

    acc = ((comparable - errors) / comparable) if comparable else None
    by_article = sorted(per.values(), key=lambda d: (-d["recognized"], d["article"]))[:5000]

    return {"ok": True,
            "stats": {
                "recognized_total": total,
                "finalized_total": comparable,  
                "errors_total": errors,
                "accuracy": acc,
                "by_article": by_article
            }}

@app.get("/health")
def health():
    st = _load_state()
    return {
        "ok": True,
        "sessions": len(st.get("sessions", {})),
        "events_path": EVENTS_PATH,
        "state_path": STATE_PATH
    }

@app.post("/v3/log/recognition_batch")
def recognition_batch(payload: RecognitionBatchIn = Body(...)):
    """
    Принимаем пачку распознанных товаров для одной сессии.
    correct_answer на этом шаге всегда оставляем пустым.
    """
    ev = {
        "ts": _utc_ts(),
        "event": "recognition_batch",
        "session_id": payload.session_id,
        "deal_id": payload.deal_id,
        "count": len(payload.items)
    }
    _append_event(ev)

    with _state_lock:
        st = _load_state()
        sess = _ensure_session(st, payload.session_id)
        for pos, it in enumerate(payload.items):
            item_dict = {
                "event": "recognized",
                "item_id": it.item_id,
                "order": it.order if it.order is not None else _parse_order(it.item_id),
                "user_query": it.user_query,
                "rag_candidates": it.rag_candidates,
                "llm_instruction": it.llm_instruction,
                "chosen": it.chosen.model_dump(),
                "correct_answer": None,  
                "meta": it.meta or {},
            }
            _upsert_item(sess, item_dict)
        sess["updated_at"] = _utc_ts()
        _save_state(st)

    return {"ok": True}

@app.post("/v3/log/finalize_table")
def finalize_table(payload: FinalizeIn = Body(...)):
    """
    Проставляем 'правильные ответы' по item_id, приходящим в порядке таблицы.
    """
    ev = {
        "ts": _utc_ts(),
        "event": "finalize_table",
        "session_id": payload.session_id,
        "count": len(payload.items)
    }
    _append_event(ev)

    with _state_lock:
        st = _load_state()
        sess = _ensure_session(st, payload.session_id)

        
        existing = {x["item_id"]: x for x in sess["items"]}
        for idx, it in enumerate(payload.items):
            if it.item_id in existing:
                entry = existing[it.item_id]
                entry["correct_answer"] = it.correct_answer
                entry["updated_at"] = _utc_ts()
            else:
                
                
                newbie = {
                    "event": "recognized",
                    "item_id": it.item_id,
                    "order": _parse_order(it.item_id) if _parse_order(it.item_id) is not None else idx,
                    "user_query": "",
                    "rag_candidates": [],
                    "llm_instruction": None,
                    "chosen": {},
                    "correct_answer": it.correct_answer,
                    "meta": {"note": "inserted_by_finalize"},
                    "created_at": _utc_ts(),
                    "updated_at": _utc_ts(),
                }
                sess["items"].append(newbie)

        
        if payload.raw_table is not None:
            sess["last_full_table"] = {
                "ts": _utc_ts(),
                "rows": payload.raw_table
            }

        
        for x in sess["items"]:
            if x.get("order") is None:
                x["order"] = _parse_order(x["item_id"])
        sess["items"].sort(key=lambda d: (999999 if d.get("order") is None else int(d["order"]), d["item_id"]))
        sess["updated_at"] = _utc_ts()
        _save_state(st)

    return {"ok": True}

@app.get("/v3/log/session/{session_id}")
def get_session(session_id: str):
    with _state_lock:
        st = _load_state()
    sess = st.get("sessions", {}).get(session_id)
    if not sess:
        return {"ok": False, "error": "session_not_found"}
    return {"ok": True, "session": sess}

@app.get("/v3/log/state")
def get_state():
    with _state_lock:
        st = _load_state()
    
    brief = {
        "sessions": {
            sid: {
                "items": len(s.get("items", [])),
                "created_at": s.get("created_at"),
                "updated_at": s.get("updated_at")
            } for sid, s in st.get("sessions", {}).items()
        }
    }
    return {"ok": True, "state": brief}

if __name__ == "__main__":
    import uvicorn
    print("Starting collector on 0.0.0.0:8070")
    uvicorn.run(app, host="0.0.0.0", port=8070)
