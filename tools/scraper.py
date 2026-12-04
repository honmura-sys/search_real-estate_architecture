"""週1回のニュース・公的資料の自動収集。

- ニュース: Google ニュースの RSS から見出しとリンクだけを集める（本文は保存しない）。
  RSS の利用条件は「個人のフィードリーダーでの閲覧用」なので、社外への配布はしない。
- 公的資料: 各機関のページのリンクを読み、キーワードに合う新しいリンクを記録する。

使い方: python3 tools/scraper.py  （結果は data/news.csv, data/updates.csv に追記）
"""
import csv, json, os, re, sys, time, datetime, urllib.error, urllib.parse, urllib.request
from html.parser import HTMLParser
from xml.etree import ElementTree as ET
from email.utils import parsedate_to_datetime

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
SEEN = os.path.join(DATA, "seen.json")
NEWS = os.path.join(DATA, "news.csv")
UPD = os.path.join(DATA, "updates.csv")
UA = "Mozilla/5.0 (compatible; research-reader/1.0)"
JST = datetime.timezone(datetime.timedelta(hours=9))
TODAY = datetime.datetime.now(JST).strftime("%Y-%m-%d")

def fetch(url, _hops=0):
    html = _fetch(url)
    m = re.search(r'http-equiv=["\']refresh["\'][^>]*URL=([^"\'>]+)', html, re.I)
    if m and _hops < 2:
        return fetch(urllib.parse.urljoin(url, m.group(1).strip()), _hops + 1)
    return html

def _fetch(url):
    last = None
    for wait in (0, 10, 30):
        time.sleep(wait)
        try:
            return _fetch_once(url)
        except urllib.error.HTTPError as e:
            last = e
            if e.code not in (429, 500, 502, 503, 504): raise
    raise last

def _fetch_once(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=30) as r:
        raw = r.read(); ct = r.headers.get("Content-Type", "")
    m = re.search(r"charset=([\w-]+)", ct) or re.search(rb'charset=["\']?([\w-]+)', raw[:3000])
    enc = (m.group(1).decode() if isinstance(m.group(1), bytes) else m.group(1)) if m else "utf-8"
    enc = {"shift_jis": "cp932", "x-sjis": "cp932", "sjis": "cp932"}.get(enc.lower(), enc)
    return raw.decode(enc, errors="replace")

def load_seen():
    if os.path.exists(SEEN):
        return json.load(open(SEEN, encoding="utf-8"))
    return {"news": [], "pages": []}

def append(path, header, rows):
    new = not os.path.exists(path)
    with open(path, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if new: w.writerow(header)
        w.writerows(rows)

def news(cfg, seen):
    seen_set = set(seen["news"]); rows = []
    days = cfg.get("news_days", 7)
    for item in cfg["news"]:
        q = f'{item["q"]} when:{days}d'
        url = "https://news.google.com/rss/search?" + urllib.parse.urlencode({"q": q, "hl": "ja", "gl": "JP", "ceid": "JP:ja"})
        try:
            root = ET.fromstring(fetch(url))
        except Exception as e:
            print("news error", item["q"], e, file=sys.stderr); continue
        for it in root.iter("item"):
            title = (it.findtext("title") or "").strip()
            src = (it.findtext("source") or "").strip()
            if src and title.endswith(" - " + src): title = title[: -len(" - " + src)]
            if any(w in title for w in cfg.get("exclude_words", [])) or src in cfg.get("exclude_sources", []): continue
            key = title + "|" + src
            if key in seen_set: continue
            seen_set.add(key)
            try: pub = parsedate_to_datetime(it.findtext("pubDate")).astimezone(JST).strftime("%Y-%m-%d")
            except Exception: pub = ""
            rows.append([TODAY, item["group"], item["q"], title, src, pub, it.findtext("link") or ""])
        time.sleep(1.5)
    seen["news"] = sorted(seen_set)
    return rows

class Links(HTMLParser):
    def __init__(self): super().__init__(); self.out = []; self._href = None; self._text = []
    def handle_starttag(self, tag, attrs):
        if tag == "a": self._href = dict(attrs).get("href"); self._text = []
    def handle_data(self, d):
        if self._href is not None: self._text.append(d)
    def handle_endtag(self, tag):
        if tag == "a" and self._href:
            self.out.append((re.sub(r"\s+", " ", "".join(self._text)).strip(), self._href)); self._href = None

def pages(cfg, seen):
    seen_set = set(seen["pages"]); rows = []
    for p in cfg["pages"]:
        first = not any(s.startswith(p["url"] + "|") for s in seen_set)
        try:
            parser = Links(); parser.feed(fetch(p["url"]))
        except Exception as e:
            print("page error", p["name"], e, file=sys.stderr); continue
        for text, href in parser.out:
            if not text or not any(k in text for k in p["keywords"]): continue
            full = urllib.parse.urljoin(p["url"], href)
            key = p["url"] + "|" + full
            if key in seen_set: continue
            seen_set.add(key)
            rows.append([TODAY, p["name"], text[:200], full, "初回取得" if first else "新着"])
        time.sleep(1.5)
    seen["pages"] = sorted(seen_set)
    return rows

def main():
    os.makedirs(DATA, exist_ok=True)
    cfg = json.load(open(os.path.join(HERE, "scrape_config.json"), encoding="utf-8"))
    seen = load_seen()
    n = news(cfg, seen); u = pages(cfg, seen)
    append(NEWS, ["取得日", "分類", "検索キーワード", "見出し", "媒体", "公開日", "リンク"], n)
    append(UPD, ["取得日", "機関", "見出し", "リンク", "区分"], u)
    json.dump(seen, open(SEEN, "w", encoding="utf-8"), ensure_ascii=False, indent=0)
    print(f"ニュース {len(n)} 件、公的資料 {len(u)} 件を追加")

if __name__ == "__main__":
    main()
