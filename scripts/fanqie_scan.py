#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
番茄扫版 · 每日采集与增量对比脚本  v1.1.0
=====================================

基于开源项目 WindXRan/fanqie-radar（MIT）的采集思路做增强：
  * 复用其字体反混淆表 decode_text（榜单页书名/作者/简介被字体加密）；
  * 修复其解析 bug：部分榜单页的 __INITIAL_STATE__ 含 JS 的 undefined，原项目 json.loads 失败会整类跳过；
  * 翻页：榜单页每页只给 10 本，用 ?offset=10/20 取到前 30 名（--depth 可调，最多 100）；
  * 补字段：榜单页自带 字数(wordNumber)、currentPos、rankPosDiff（平台给出的较昨日排名变化）；
    再请求公开接口 /api/book/info 取 标签(categoryV2)、未加密简介；
  * 上架时间：番茄公开页面不直接给出，用书籍 ID（雪花 ID，高 32 位为创建时间戳）推算，属近似值；
  * 评分、收藏数：番茄网页版公开页面/接口均不展示，留空（null），不编造。

只采集公开榜单元数据，不下载任何正文。

用法：
  python fanqie_scan.py                 # 采集 -> 保存快照 -> 对比昨日 -> 导出 Excel 日报
  python fanqie_scan.py --depth 20      # 每个分类取前 20 名
  python fanqie_scan.py --no-detail     # 不请求详情接口（更快，但没有标签）
  python fanqie_scan.py --report-only   # 不联网，只用已有快照重新生成日报
  python fanqie_scan.py --import-radar DIR   # 不联网，把 fanqie-radar 原始输出目录转换成快照
"""
from __future__ import annotations

__version__ = "1.1.0"

import argparse
import json
import os
import random
import re
import shutil
import sys
import time
import urllib.error
import urllib.request
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

HERE = Path(__file__).resolve().parent
BASE = "https://fanqienovel.com"

# ── 字体反混淆：优先用 fanqie-radar 自带的 decode_text ─────────────────
try:
    from fanqie_index.scraper import decode_text as _radar_decode  # type: ignore
    _DECODE_SRC = "fanqie-radar"
except Exception:  # 未安装时尝试从同级/上级目录的克隆仓库导入
    _radar_decode = None
    for cand in [HERE / "fanqie-radar" / "src", HERE.parent / "fanqie-radar" / "src",
                 HERE.parent.parent / "research" / "fanqie-radar" / "src"]:
        if (cand / "fanqie_index" / "scraper.py").exists():
            sys.path.insert(0, str(cand))
            try:
                from fanqie_index.scraper import decode_text as _radar_decode  # type: ignore
                _DECODE_SRC = "fanqie-radar(local)"
                break
            except Exception:
                pass


def decode_text(text: str) -> str:
    if not text:
        return ""
    if _radar_decode:
        return _radar_decode(text)
    # 没有 fanqie-radar 时无法解码字体加密字符，原样返回（详情接口的文本不受影响）
    return text


# ── 榜单配置（与 fanqie-radar 一致：gender 1=男 0=女；type 1=新书 2=阅读）──
RANKS = [
    {"gender": 1, "type": 1, "channel": "男频", "rank_type": "新书榜", "entry": "1141"},
    {"gender": 1, "type": 2, "channel": "男频", "rank_type": "阅读榜", "entry": "1141"},
    {"gender": 0, "type": 1, "channel": "女频", "rank_type": "新书榜", "entry": "1139"},
    {"gender": 0, "type": 2, "channel": "女频", "rank_type": "阅读榜", "entry": "1139"},
]
UNAVAILABLE = [
    {"channel": "男频/女频", "rank_type": "飙升榜",
     "reason": "番茄小说网页版公开排行榜只有 阅读榜/新书榜，没有飙升榜；飙升情况由本脚本按昨日快照计算的排名变化体现"},
    {"channel": "短篇", "rank_type": "新书榜/飙升榜/阅读榜",
     "reason": "番茄短篇（短故事）榜单只在 App 内提供，网页版没有公开的短篇榜单页，无法匿名采集"},
]

UA_LIST = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
]


def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def http_get(url: str, timeout: int = 20, retries: int = 3) -> str:
    last = None
    for i in range(retries):
        try:
            req = urllib.request.Request(url, headers={
                "User-Agent": random.choice(UA_LIST),
                "Referer": BASE + "/",
                "Accept": "text/html,application/json,*/*;q=0.8",
                "Accept-Language": "zh-CN,zh;q=0.9",
            })
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.read().decode("utf-8", errors="replace")
        except Exception as e:  # noqa
            last = e
            time.sleep(2 * (i + 1))
    raise RuntimeError(f"请求失败 {url}: {last}")


def parse_state(html: str) -> dict:
    i = html.find("window.__INITIAL_STATE__=")
    if i < 0:
        return {}
    txt = html[i + len("window.__INITIAL_STATE__="):]
    # 修复：番茄部分页面输出 JS 字面量 undefined（非法 JSON）
    txt = re.sub(r":\s*undefined\b", ":null", txt)
    try:
        obj, _ = json.JSONDecoder().raw_decode(txt)
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


def to_int(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip().replace(",", "")
    m = re.match(r"^([\d.]+)\s*(万|亿)?", s)
    if not m:
        return None
    n = float(m.group(1))
    if m.group(2) == "万":
        n *= 10000
    elif m.group(2) == "亿":
        n *= 100000000
    return int(round(n))


def snowflake_date(sid: str) -> str:
    """番茄书籍 ID 为雪花 ID，高 32 位是 Unix 秒级创建时间。用作上架时间的近似值。"""
    try:
        ts = int(sid) >> 32
        if 1262304000 < ts < time.time() + 86400:
            return datetime.fromtimestamp(ts).strftime("%Y-%m-%d")
    except Exception:
        pass
    return ""


def categories_from(html: str, state: dict, gender: int, rtype: int) -> list[dict]:
    cats, seen = [], set()
    for href, cid, name in re.findall(rf'href="(/rank/{gender}_{rtype}_(\d+))"[^>]*>([^<]+)</a>', html):
        name = name.strip()
        if cid not in seen and name:
            seen.add(cid)
            cats.append({"id": cid, "name": name})
    return cats


def scrape_category(gender, rtype, cid, cname, channel, rank_name, depth, sleep_s) -> list[dict]:
    books = []
    for offset in range(0, depth, 10):
        url = f"{BASE}/rank/{gender}_{rtype}_{cid}" + (f"?offset={offset}&limit=10" if offset else "")
        try:
            html = http_get(url)
        except Exception as e:
            log(f"    ✗ {cname} offset={offset} 请求失败：{e}")
            break
        state = parse_state(html)
        bl = ((state.get("rank") or {}).get("book_list")) or []
        if not bl:
            break
        for idx, b in enumerate(bl):
            bid = str(b.get("bookId") or b.get("book_id") or "")
            pos = b.get("currentPos") or (offset + idx + 1)
            reads = to_int(b.get("read_count")) or to_int(b.get("reading_count")) or to_int(b.get("readCount"))
            cs = str(b.get("creationStatus", ""))
            books.append({
                "rank_type": rank_name,
                "channel": channel,
                "category": cname,
                "rank": int(pos),
                "title": decode_text(str(b.get("bookName") or "")).strip(),
                "author": decode_text(str(b.get("author") or "")).strip(),
                "score": None,
                "favorites": None,
                "words": to_int(b.get("wordNumber")),
                "reads": reads,
                "publish_time": snowflake_date(bid),
                "publish_time_note": "按书籍ID推算（近似）",
                "tags": [],
                "intro": decode_text(str(b.get("abstract") or "")).replace("\n", " ").strip(),
                "url": f"{BASE}/page/{bid}" if bid else "",
                "book_id": bid,
                "status": "完结" if cs == "0" else ("连载中" if cs == "1" else ""),
                "platform_rank_change": b.get("rankPosDiff"),
            })
        if len(bl) < 10:
            break
        time.sleep(sleep_s)
    return books


def enrich_details(books: list[dict], cache_path: Path, sleep_s: float) -> None:
    cache = {}
    if cache_path.exists():
        try:
            cache = json.loads(cache_path.read_text(encoding="utf-8"))
        except Exception:
            cache = {}
    ids = []
    for b in books:
        if b["book_id"] and b["book_id"] not in ids:
            ids.append(b["book_id"])
    todo = [i for i in ids if i not in cache or not cache[i].get("tags")]
    log(f"详情补全：共 {len(ids)} 本，需请求 {len(todo)} 本（其余命中缓存）")
    for n, bid in enumerate(todo, 1):
        try:
            raw = http_get(f"{BASE}/api/book/info?bookId={bid}", retries=2)
            d = (json.loads(raw) or {}).get("data") or {}
        except Exception:
            d = {}
        if d:
            tags = []
            try:
                for c in json.loads(d.get("categoryV2") or "[]"):
                    nm = c.get("Name")
                    if nm and nm not in tags:
                        tags.append(nm)
            except Exception:
                pass
            cache[bid] = {
                "tags": tags,
                "title": (d.get("bookName") or "").strip(),
                "author": (d.get("authorName") or d.get("author") or "").strip(),
                "intro": (d.get("abstract") or "").replace("\n", " ").strip(),
                "words": to_int(d.get("wordNumber")),
            }
        if n % 50 == 0:
            log(f"  详情进度 {n}/{len(todo)}")
            cache_path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
        time.sleep(sleep_s)
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
    for b in books:
        c = cache.get(b["book_id"])
        if not c:
            continue
        b["tags"] = c.get("tags") or []
        if c.get("title"):
            b["title"] = c["title"]
        if c.get("author"):
            b["author"] = c["author"]
        if c.get("intro"):
            b["intro"] = c["intro"]
        if not b.get("words") and c.get("words"):
            b["words"] = c["words"]


def scrape_all(depth: int, sleep_s: float, detail: bool, detail_sleep: float, cache_path: Path,
               max_categories: int = 0) -> dict:
    all_books, stats = [], []
    for rc in RANKS:
        init_url = f"{BASE}/rank/{rc['gender']}_{rc['type']}_{rc['entry']}"
        name = rc["channel"] + rc["rank_type"]
        try:
            html = http_get(init_url)
        except Exception as e:
            log(f"✗ {name} 入口页失败：{e}")
            stats.append({"board": name, "categories": 0, "books": 0, "error": str(e)})
            continue
        state = parse_state(html)
        cats = categories_from(html, state, rc["gender"], rc["type"])
        if max_categories:
            cats = cats[:max_categories]
        log(f"{name}：{len(cats)} 个分类")
        cnt, empty = 0, []
        for k, c in enumerate(cats, 1):
            bs = scrape_category(rc["gender"], rc["type"], c["id"], c["name"], rc["channel"],
                                 rc["rank_type"], depth, sleep_s)
            if not bs:
                empty.append(c["name"])
            cnt += len(bs)
            all_books.extend(bs)
            log(f"  ({k}/{len(cats)}) {c['name']}: {len(bs)} 本")
            time.sleep(sleep_s)
        stats.append({"board": name, "categories": len(cats), "books": cnt, "empty_categories": empty})
    if detail and all_books:
        enrich_details(all_books, cache_path, detail_sleep)
    now = datetime.now()
    return {
        "schema": "fanqie-scan-snapshot",
        "version": __version__,
        "date": now.strftime("%Y-%m-%d"),
        "generated_at": now.strftime("%Y-%m-%d %H:%M:%S"),
        "source": "fanqienovel.com 公开榜单页 + /api/book/info（基于 WindXRan/fanqie-radar 增强）",
        "demo": False,
        "depth": depth,
        "decode": _DECODE_SRC if _radar_decode else "none",
        "boards": stats,
        "unavailable": UNAVAILABLE,
        "notes": {
            "score": "番茄网页版公开页面不展示评分，留空",
            "favorites": "番茄网页版公开页面不展示收藏数，留空",
            "publish_time": "按书籍ID（雪花ID）推算的创建日期，近似上架时间",
        },
        "books": all_books,
    }


# ── 兼容 fanqie-radar 原始输出 ─────────────────────────────────────
def convert_radar_dir(src: Path, date_hint: str = "") -> dict:
    books, stats = [], []
    files = sorted(src.glob("fanqie_*_ranks_*.json"))
    by_date: dict[str, list[Path]] = {}
    for f in files:
        m = re.search(r"_ranks_(\d{8})\.json$", f.name)
        if m:
            by_date.setdefault(m.group(1), []).append(f)
    if not by_date:
        raise SystemExit(f"{src} 中没有 fanqie-radar 输出文件")
    day = date_hint or max(by_date)
    for f in by_date.get(day, []):
        d = json.loads(f.read_text(encoding="utf-8"))
        rt = d.get("rank_type", "")
        channel = "女频" if "女" in rt else "男频"
        rank_type = "新书榜" if "新书" in rt else ("阅读榜" if "阅读" in rt else rt)
        n = 0
        for c in d.get("categories", []):
            for i, b in enumerate(c.get("books", []), 1):
                bid = str(b.get("bookid") or "")
                books.append({
                    "rank_type": rank_type, "channel": channel, "category": c.get("name", ""),
                    "rank": i, "title": b.get("title", ""), "author": b.get("author", ""),
                    "score": None, "favorites": None, "words": to_int(b.get("words")),
                    "reads": to_int(b.get("reads")), "publish_time": snowflake_date(bid),
                    "publish_time_note": "按书籍ID推算（近似）", "tags": [],
                    "intro": (b.get("intro") or "").replace("\n", " "),
                    "url": b.get("url") or (f"{BASE}/page/{bid}" if bid else ""),
                    "book_id": bid, "status": b.get("status", ""), "platform_rank_change": None,
                })
                n += 1
        stats.append({"board": channel + rank_type, "books": n})
    return {
        "schema": "fanqie-scan-snapshot", "version": __version__,
        "date": f"{day[:4]}-{day[4:6]}-{day[6:]}",
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source": f"由 fanqie-radar 原始输出转换（{src}）", "demo": False,
        "boards": stats, "unavailable": UNAVAILABLE, "books": books,
    }


# ── 快照读写（兼容多种 JSON 结构）──────────────────────────────────
def normalize_snapshot(d) -> dict:
    """把 today.json / 导入 JSON 统一成 {date, books:[...]}，字段名统一为英文键。"""
    alias = {
        "rank_type": ["rank_type", "榜单类型", "rankType", "board"],
        "channel": ["channel", "频道", "gender"],
        "category": ["category", "分类", "categoryName"],
        "rank": ["rank", "当前排名", "排名", "currentPos", "position"],
        "title": ["title", "书名", "bookName", "name"],
        "author": ["author", "作者", "authorName"],
        "score": ["score", "评分"],
        "favorites": ["favorites", "收藏数", "收藏", "shelf"],
        "words": ["words", "字数", "wordNumber", "word_count"],
        "reads": ["reads", "当前在读", "在读", "read_count", "readCount", "reading_count"],
        "publish_time": ["publish_time", "上架时间", "publishTime"],
        "tags": ["tags", "标签"],
        "intro": ["intro", "简介", "abstract"],
        "url": ["url", "作品链接", "link"],
        "book_id": ["book_id", "bookid", "bookId", "id"],
    }

    def pick(b, k):
        for a in alias[k]:
            if a in b and b[a] not in (None, ""):
                return b[a]
        return None

    def conv(b, channel="", rank_type="", category="", idx=0):
        ch = pick(b, "channel") or channel
        ch = {"female": "女频", "male": "男频", "女": "女频", "男": "男频"}.get(str(ch), ch)
        rt = str(pick(b, "rank_type") or rank_type)
        for x in ("女频", "男频"):
            if rt.startswith(x):
                ch = ch or x
                rt = rt[len(x):]
        tags = pick(b, "tags") or []
        if isinstance(tags, str):
            tags = [t for t in re.split(r"[,，/、|\s]+", tags) if t]
        bid = str(pick(b, "book_id") or "")
        url = pick(b, "url") or ""
        if not bid:
            m = re.search(r"/page/(\d+)", str(url))
            bid = m.group(1) if m else ""
        return {
            "rank_type": rt, "channel": ch, "category": pick(b, "category") or category,
            "rank": to_int(pick(b, "rank")) or (idx + 1),
            "title": str(pick(b, "title") or "").strip(), "author": str(pick(b, "author") or "").strip(),
            "score": pick(b, "score"), "favorites": to_int(pick(b, "favorites")),
            "words": to_int(pick(b, "words")), "reads": to_int(pick(b, "reads")),
            "publish_time": pick(b, "publish_time") or "", "tags": tags,
            "intro": str(pick(b, "intro") or "").replace("\n", " "),
            "url": url or (f"{BASE}/page/{bid}" if bid else ""), "book_id": bid,
            "status": b.get("status", ""),
            "platform_rank_change": b.get("platform_rank_change", b.get("rankPosDiff")),
        }

    out = {"date": "", "generated_at": "", "demo": False, "books": [], "unavailable": []}
    if isinstance(d, list):
        out["books"] = [conv(b, idx=i) for i, b in enumerate(d)]
        return out
    date = str(d.get("date") or "")
    if re.fullmatch(r"\d{8}", date):
        date = f"{date[:4]}-{date[4:6]}-{date[6:]}"
    out["date"] = date
    out["generated_at"] = d.get("generated_at", "")
    out["demo"] = bool(d.get("demo"))
    out["unavailable"] = d.get("unavailable", [])
    if isinstance(d.get("books"), list):
        out["books"] = [conv(b, idx=i) for i, b in enumerate(d["books"])]
    elif isinstance(d.get("categories"), list):  # fanqie-radar 原始格式
        rt = d.get("rank_type", "")
        for c in d["categories"]:
            for i, b in enumerate(c.get("books", [])):
                out["books"].append(conv(b, rank_type=rt, category=c.get("name", ""), idx=i))
    elif isinstance(d.get("boards"), list) and d["boards"] and isinstance(d["boards"][0], dict) and "rows" in d["boards"][0]:
        for bd in d["boards"]:
            for i, b in enumerate(bd.get("rows", [])):
                out["books"].append(conv(b, rank_type=bd.get("name", ""), idx=i))
    return out


def load_snapshot(p: Path) -> dict | None:
    try:
        return normalize_snapshot(json.loads(p.read_text(encoding="utf-8")))
    except Exception as e:
        log(f"读取 {p} 失败：{e}")
        return None


def key_of(b) -> str:
    return f"{b.get('title','').strip()}||{b.get('author','').strip()}"


# ── 增量与黑马 ──────────────────────────────────────────────────
def compare(today: dict, prev: dict | None, max_words=300000, min_delta=20000, min_rise=10) -> list[dict]:
    prev_map: dict[tuple, dict] = {}
    if prev:
        for b in prev["books"]:
            prev_map[(b["rank_type"], b["channel"], b["category"], key_of(b))] = b
    rows = []
    for b in today["books"]:
        r = dict(b)
        p = prev_map.get((b["rank_type"], b["channel"], b["category"], key_of(b)))
        r["prev_rank"] = p["rank"] if p else None
        r["rank_change"] = None
        r["reads_delta"] = None
        r["change_source"] = ""
        r["is_new"] = False
        if prev:
            if p:
                if p.get("rank") is not None and b.get("rank") is not None:
                    r["rank_change"] = int(p["rank"]) - int(b["rank"])  # 正数=上升
                if p.get("reads") is not None and b.get("reads") is not None:
                    r["reads_delta"] = int(b["reads"]) - int(p["reads"])
                r["change_source"] = "昨日快照"
            else:
                r["is_new"] = True
                r["change_source"] = "新上榜"
        else:
            pc = b.get("platform_rank_change")
            if isinstance(pc, (int, float)):
                r["rank_change"] = int(pc)
                r["change_source"] = "平台标注(较昨日)"
        w = r.get("words")
        cond_delta = r["reads_delta"] is not None and r["reads_delta"] >= min_delta
        cond_rise = r["rank_change"] is not None and r["rank_change"] >= min_rise
        r["is_dark_horse"] = bool(w is not None and w <= max_words and (cond_delta or cond_rise))
        reasons = []
        if cond_delta:
            reasons.append(f"日增在读+{r['reads_delta']}")
        if cond_rise:
            reasons.append(f"排名跃升{r['rank_change']}位")
        r["dark_horse_reason"] = "、".join(reasons) if r["is_dark_horse"] else ""
        rows.append(r)
    return rows


STOP = set("的了是在我你他她它们和与也就都而及或一个这那有没不很太被把让给对从到上着为之以其于而又再还已将会能要可以如果因为所以但是然后自己什么怎么这个那个不是没有我们你们他们她们开始之后以前现在已经知道觉得看到时候东西一样这么那么如何为何只是可是不过于是因此由于并且或者以及虽然但是然而于是".split())
HOT_WORDS = ["重生", "穿越", "穿书", "系统", "空间", "团宠", "马甲", "大佬", "战神", "神医", "赘婿", "逆袭", "复仇",
             "打脸", "甜宠", "先婚后爱", "追妻", "火葬场", "离婚", "闪婚", "替嫁", "和离", "休夫", "侯府", "将军",
             "王爷", "公主", "太子", "皇帝", "皇后", "王妃", "嫡女", "庶女", "真假千金", "千金", "豪门", "总裁", "夫人",
             "萌宝", "团宠", "年代", "七零", "八零", "六零", "知青", "种田", "经商", "美食", "基建", "荒岛", "末世",
             "囤货", "天灾", "星际", "机甲", "无限流", "规则怪谈", "怪谈", "诡异", "悬疑", "推理", "刑侦", "灵异",
             "玄学", "算命", "直播", "综艺", "娱乐圈", "影后", "顶流", "恋综", "校园", "学霸", "高考", "青春", "暗恋",
             "竹马", "青梅", "救赎", "双向奔赴", "破镜重圆", "白月光", "朱砂痣", "替身", "病娇", "疯批", "偏执", "禁欲",
             "清冷", "反派", "炮灰", "恶毒", "女配", "男配", "对照组", "全家", "极品", "亲戚", "婆媳", "萌娃", "福宝",
             "锦鲤", "玄幻", "仙侠", "修仙", "修真", "宗门", "剑修", "无敌", "签到", "悟性", "模拟器", "长生", "洪荒",
             "西游", "三国", "大明", "大秦", "大唐", "历史", "科举", "县令", "领主", "西幻", "魔法", "巫师", "御兽",
             "全民", "求生", "游戏", "电竞", "体育", "足球", "篮球", "都市", "高武", "神豪", "首富", "鉴宝", "四合院",
             "四合院", "亮剑", "同人", "综漫", "火影", "海贼", "奥特", "盗墓", "风水", "四合院", "宫斗", "宅斗",
             "读心", "心声", "弹幕", "吐槽", "沙雕", "搞笑", "脑洞", "双洁", "双强", "强强", "1v1", "HE", "清醒",
             "独立", "女性成长", "大女主", "男频", "女频", "短篇", "爽文", "躺平", "摆烂", "咸鱼", "开局", "觉醒",
             "异能", "兽世", "虫族", "ABO", "哨向", "快穿", "诸天", "聊天群", "国运", "幕后", "扮演", "扮演者"]


def hotwords(books: list[dict], top: int = 50) -> list[tuple[str, int, int]]:
    """返回 [(词, 出现次数, 出现在几本书)]。词典词 + 标签，按书去重统计。"""
    cnt_books = Counter()
    cnt_total = Counter()
    seen_books = set()
    for b in books:
        k = key_of(b)
        text = (b.get("title") or "")
        found = set()
        for w in set(HOT_WORDS):
            c = text.count(w)
            if c:
                found.add(w)
                cnt_total[w] += c
        for t in b.get("tags") or []:
            t = str(t).strip()
            if t and t not in STOP and len(t) >= 2:
                if t not in found:
                    cnt_total[t] += 1
                found.add(t)
        if k in seen_books:
            # 同一本书出现在多个榜单时，标签/书名词只按书计一次，但仍计入榜单维度前已处理
            continue
        seen_books.add(k)
        for w in found:
            cnt_books[w] += 1
    items = [(w, cnt_total[w], cnt_books[w]) for w in cnt_books]
    items.sort(key=lambda x: (-x[2], -x[1], x[0]))
    return items[:top]


# ── Excel 日报 ──────────────────────────────────────────────────
def fmt_change(r) -> str:
    if r.get("is_new"):
        return "新上榜"
    c = r.get("rank_change")
    if c is None:
        return "—"
    return f"↑{c}" if c > 0 else (f"↓{-c}" if c < 0 else "→0")


def write_excel(rows: list[dict], meta: dict, out: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="C0392B")
    red_fill = PatternFill("solid", fgColor="FDE2E1")
    red_font = Font(color="C0392B", bold=True)

    cols = [
        ("频道", "channel"), ("榜单类型", "rank_type"), ("分类", "category"), ("当前排名", "rank"),
        ("排名变化", None), ("书名", "title"), ("作者", "author"), ("评分", "score"), ("收藏数", "favorites"),
        ("字数", "words"), ("当前在读", "reads"), ("在读日增量", "reads_delta"), ("上架时间", "publish_time"),
        ("标签", None), ("状态", "status"), ("黑马", None), ("命中原因", "dark_horse_reason"),
        ("简介", "intro"), ("作品链接", "url"),
    ]

    def val(r, name, key):
        if name == "排名变化":
            return fmt_change(r)
        if name == "标签":
            return "、".join(r.get("tags") or [])
        if name == "黑马":
            return "🔥黑马" if r.get("is_dark_horse") else ""
        v = r.get(key)
        return "—" if v is None else v

    def sheet(ws, data):
        ws.append([c[0] for c in cols])
        for cell in ws[1]:
            cell.font = head_font
            cell.fill = head_fill
            cell.alignment = Alignment(horizontal="center")
        for r in data:
            ws.append([val(r, n, k) for n, k in cols])
            row_idx = ws.max_row
            link_col = len(cols)
            if r.get("url"):
                ws.cell(row=row_idx, column=link_col).hyperlink = r["url"]
                ws.cell(row=row_idx, column=link_col).font = Font(color="0563C1", underline="single")
            if r.get("is_dark_horse"):
                for c in range(1, len(cols) + 1):
                    ws.cell(row=row_idx, column=c).fill = red_fill
                ws.cell(row=row_idx, column=6).font = red_font
        widths = [8, 10, 12, 9, 9, 32, 14, 7, 9, 10, 11, 11, 12, 26, 8, 8, 24, 60, 40]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    ws1 = wb.active
    ws1.title = "今日黑马飙升榜"
    horses = [r for r in rows if r.get("is_dark_horse")]
    horses.sort(key=lambda r: (-(r["reads_delta"] or 0), -(r["rank_change"] or 0)))
    sheet(ws1, horses)
    if not horses:
        ws1.append(["（今日没有满足黑马条件的作品" + ("；没有昨日快照，无法计算在读日增量）" if not meta.get("prev_date") else "）")])

    ws2 = wb.create_sheet("全量榜单明细")
    order = {"短篇": 0, "女频": 1, "男频": 2}
    allrows = sorted(rows, key=lambda r: (order.get(r["channel"], 9), r["rank_type"], r["category"], r["rank"]))
    sheet(ws2, allrows)

    ws3 = wb.create_sheet("高频热词统计")
    ws3.append(["排名", "热词", "出现在几本书", "出现次数"])
    for cell in ws3[1]:
        cell.font = head_font
        cell.fill = head_fill
    for i, (w, total, nb) in enumerate(hotwords(rows, 50), 1):
        ws3.append([i, w, nb, total])
    for col, w in zip("ABCD", [8, 18, 14, 12]):
        ws3.column_dimensions[col].width = w

    ws4 = wb.create_sheet("说明")
    lines = [
        ["生成时间", meta.get("generated_at", "")],
        ["今日快照日期", meta.get("date", "")],
        ["对比基准", meta.get("prev_date") or "无昨日快照（排名变化取平台标注的较昨日变化；在读日增量无法计算）"],
        ["黑马规则", "字数 <= 30万 且（单日在读增量 >= 2万 或 排名跃升 >= 10位）"],
        ["评分 / 收藏数", "番茄网页版公开页面不展示，留空"],
        ["上架时间", "按书籍ID推算的创建日期，近似值"],
        ["飙升榜", "番茄网页版公开榜单没有飙升榜"],
        ["短篇", "短篇（短故事）榜单仅 App 内可见，网页版无法采集"],
        ["脚本版本", __version__],
    ]
    for l in lines:
        ws4.append(l)
    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 90
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


# ── 主流程 ──────────────────────────────────────────────────────
def find_previous(snap_dir: Path, today: str) -> tuple[Path | None, str]:
    """优先取昨天的快照；没有就取今天之前最近的一份。"""
    files = sorted(snap_dir.glob("snapshot_*.json"))
    dated = []
    for f in files:
        m = re.search(r"snapshot_(\d{4}-\d{2}-\d{2})\.json$", f.name)
        if m and m.group(1) < today:
            dated.append((m.group(1), f))
    if not dated:
        return None, ""
    y = (datetime.strptime(today, "%Y-%m-%d") - timedelta(days=1)).strftime("%Y-%m-%d")
    for d, f in dated:
        if d == y:
            return f, d
    return dated[-1][1], dated[-1][0]


def main():
    ap = argparse.ArgumentParser(description="番茄扫版：每日采集 + 昨日增量 + 黑马筛选 + Excel 日报")
    ap.add_argument("--data-dir", default=str(HERE.parent / "data"), help="数据目录（默认脚本上级目录的 data/）")
    ap.add_argument("--reports-dir", default=str(HERE.parent / "reports"), help="Excel 日报输出目录")
    ap.add_argument("--depth", type=int, default=30, help="每个分类取前 N 名（10 的倍数，最多 100，默认 30）")
    ap.add_argument("--sleep", type=float, default=0.8, help="榜单页请求间隔秒（默认 0.8）")
    ap.add_argument("--detail-sleep", type=float, default=0.25, help="详情接口请求间隔秒（默认 0.25）")
    ap.add_argument("--no-detail", action="store_true", help="不请求详情接口（不补标签）")
    ap.add_argument("--max-categories", type=int, default=0, help="调试用：每个榜只抓前 N 个分类")
    ap.add_argument("--report-only", action="store_true", help="不采集，只用已有快照重新生成日报")
    ap.add_argument("--import-radar", default="", help="不联网，把 fanqie-radar 原始输出目录转换为今日快照")
    ap.add_argument("--no-rotate", action="store_true", help="不更新 data/today.json 与 data/yesterday.json（仅存档）")
    a = ap.parse_args()

    data_dir = Path(a.data_dir)
    snap_dir = data_dir / "snapshots"
    snap_dir.mkdir(parents=True, exist_ok=True)
    today_s = datetime.now().strftime("%Y-%m-%d")

    if a.report_only:
        tj0 = data_dir / "today.json"
        files = sorted(snap_dir.glob("snapshot_*.json"))
        if tj0.exists():
            snap = load_snapshot(tj0)
        elif files:
            snap = load_snapshot(files[-1])
        else:
            raise SystemExit("没有可用快照")
        today_s = (snap or {}).get("date") or today_s
    elif a.import_radar:
        snap = convert_radar_dir(Path(a.import_radar))
        today_s = snap["date"]
    else:
        depth = max(10, min(100, a.depth // 10 * 10))
        log(f"番茄扫版采集 v{__version__} 开始（每分类前 {depth} 名）")
        snap = scrape_all(depth, a.sleep, not a.no_detail, a.detail_sleep,
                          data_dir / "book_detail_cache.json", a.max_categories)
        today_s = snap["date"]

    if not snap or not snap.get("books"):
        log("✗ 本次没有抓到任何书籍，保留原有 today.json 不变。请检查网络或站点是否改版/风控。")
        sys.exit(2)

    snap_path = snap_dir / f"snapshot_{today_s}.json"
    snap_path.write_text(json.dumps(snap, ensure_ascii=False, indent=1), encoding="utf-8")
    log(f"今日快照已保存：{snap_path}（{len(snap['books'])} 条榜单记录）")

    prev_path, prev_date = find_previous(snap_dir, today_s)
    prev = load_snapshot(prev_path) if prev_path else None
    if not a.no_rotate:
        tj, yj = data_dir / "today.json", data_dir / "yesterday.json"
        if tj.exists():
            old = load_snapshot(tj)
            if old and old.get("date") and old["date"] < today_s and not old.get("demo"):
                # 上一份 today 若比找到的基准更新，则以它为昨日
                if not prev_date or old["date"] > prev_date:
                    shutil.copyfile(tj, snap_dir / f"snapshot_{old['date']}.json")
                    prev, prev_date = old, old["date"]
                shutil.copyfile(tj, yj)
            elif old and old.get("demo"):
                if yj.exists():
                    yj.unlink()
        if prev_path and prev_date and not (yj.exists() and (load_snapshot(yj) or {}).get("date") == prev_date):
            shutil.copyfile(prev_path, yj)
        shutil.copyfile(snap_path, tj)
        log(f"已更新 {tj}" + (f"，昨日基准 {prev_date}" if prev_date else "（暂无昨日快照）"))

    rows = compare(snap, prev)
    horses = sum(1 for r in rows if r["is_dark_horse"])
    out = Path(a.reports_dir) / f"番茄扫版日报_{today_s}.xlsx"
    meta = {"date": today_s, "prev_date": prev_date, "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    try:
        write_excel(rows, meta, out)
        log(f"Excel 日报已生成：{out}")
    except ImportError:
        log("未安装 openpyxl，跳过 Excel 导出（pip install openpyxl）")
    uniq = len({key_of(b) for b in snap["books"]})
    log(f"完成：榜单记录 {len(rows)} 条 / 去重 {uniq} 本；黑马 {horses} 条；对比基准：{prev_date or '无'}")


if __name__ == "__main__":
    main()
