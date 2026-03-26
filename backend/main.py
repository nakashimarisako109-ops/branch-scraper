from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin, urlparse
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re
import time
import io
from datetime import datetime

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ── パターン定義 ──────────────────────────────────────────
ADDRESS_PATTERN = re.compile(r'〒?\d{3}[-ー]\d{4}.{5,60}')
TEL_PATTERN = re.compile(r'(?:TEL|Tel|tel|電話)[^\d]*(\d[\d\-\(\)／ ]{7,15}\d)')
FAX_PATTERN = re.compile(r'(?:FAX|Fax|fax)[^\d]*(\d[\d\-\(\)／ ]{7,15}\d)')

CATEGORY_KEYWORDS = {
    "物流センター": ["物流センター","ロジスティクスセンター","ALC","FLC","TBC","配送センター","DCセンター"],
    "医薬品センター": ["医薬品センター","薬品センター"],
    "支店": ["支店"],
    "営業所": ["営業所","営業部"],
    "事業所": ["事業所"],
    "本社": ["本社","本部"],
    "工場": ["工場","プラント"],
    "研究所": ["研究所","研究センター","R&D"],
}

PREFECTURES = [
    "北海道","青森県","岩手県","宮城県","秋田県","山形県","福島県",
    "茨城県","栃木県","群馬県","埼玉県","千葉県","東京都","神奈川県",
    "新潟県","富山県","石川県","福井県","山梨県","長野県","岐阜県",
    "静岡県","愛知県","三重県","滋賀県","京都府","大阪府","兵庫県",
    "奈良県","和歌山県","鳥取県","島根県","岡山県","広島県","山口県",
    "徳島県","香川県","愛媛県","高知県","福岡県","佐賀県","長崎県",
    "熊本県","大分県","宮崎県","鹿児島県","沖縄県"
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"
}

# ── ヘルパー関数 ──────────────────────────────────────────
def get_category(name: str) -> str:
    for cat, keywords in CATEGORY_KEYWORDS.items():
        if any(k in name for k in keywords):
            return cat
    return "拠点"

def get_prefecture(address: str) -> str:
    for p in PREFECTURES:
        if p in address:
            return p
    return ""

def fetch_page(url: str):
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        r.encoding = r.apparent_encoding
        return BeautifulSoup(r.text, "html.parser"), r.url
    except Exception:
        return None, url

def is_same_domain(url: str, base: str) -> bool:
    return urlparse(url).netloc == urlparse(base).netloc

def extract_branches(soup, url: str, company_name: str) -> list:
    branches = []

    # ① テーブル形式（th/td）
    for table in soup.find_all("table"):
        entry = {}
        for row in table.find_all("tr"):
            cells = row.find_all(["th", "td"])
            if len(cells) >= 2:
                key = cells[0].get_text(strip=True)
                val = cells[1].get_text(strip=True)
                if any(k in key for k in ["住所", "所在地"]):
                    entry["住所"] = val
                elif any(k in key for k in ["TEL", "Tel", "電話"]):
                    entry["電話番号"] = val
                elif any(k in key for k in ["FAX", "Fax"]):
                    entry["FAX"] = val
        if entry.get("住所"):
            branches.append(entry)

    # ② dl/dt/dd 形式
    for dl in soup.find_all("dl"):
        entry = {}
        for dt, dd in zip(dl.find_all("dt"), dl.find_all("dd")):
            key = dt.get_text(strip=True)
            val = dd.get_text(strip=True)
            if any(k in key for k in ["住所", "所在地"]):
                entry["住所"] = val
            elif any(k in key for k in ["TEL", "Tel", "電話"]):
                entry["電話番号"] = val
            elif any(k in key for k in ["FAX", "Fax"]):
                entry["FAX"] = val
        if entry.get("住所"):
            branches.append(entry)

    # ③ 見出し → 直後のテキストから住所・TEL・FAX を検出
    for h in soup.find_all(["h2", "h3", "h4"]):
        name = h.get_text(strip=True)
        if not (2 <= len(name) <= 30):
            continue
        entry = {"拠点名": name}
        sibling = h.find_next_sibling()
        count = 0
        while sibling and count < 6:
            stext = sibling.get_text(separator="\n", strip=True)
            if not entry.get("住所"):
                m = ADDRESS_PATTERN.search(stext)
                if m:
                    entry["住所"] = m.group(0).strip()
            if not entry.get("電話番号"):
                m = TEL_PATTERN.search(stext)
                if m:
                    entry["電話番号"] = m.group(1)
            if not entry.get("FAX"):
                m = FAX_PATTERN.search(stext)
                if m:
                    entry["FAX"] = m.group(1)
            sibling = sibling.find_next_sibling()
            count += 1
        if entry.get("住所"):
            branches.append(entry)

    # 重複排除 & 共通フィールド付与
    seen, result = set(), []
    for b in branches:
        addr = b.get("住所", "")
        if not addr or addr in seen:
            continue
        seen.add(addr)
        name = b.get("拠点名", "")
        result.append({
            "企業名": company_name,
            "カテゴリ": get_category(name),
            "拠点名": name,
            "都道府県": get_prefecture(addr),
            "住所": addr,
            "電話番号": b.get("電話番号", ""),
            "FAX": b.get("FAX", ""),
            "出所URL": url,
        })
    return result

def collect_links(soup, base_url: str, current_url: str) -> set:
    links = set()
    base_path = urlparse(base_url).path.rstrip("/")
    for a in soup.find_all("a", href=True):
        full = urljoin(current_url, a["href"])
        parsed = urlparse(full)
        if not is_same_domain(full, base_url):
            continue
        if not parsed.path.startswith(base_path):
            continue
        clean = parsed._replace(fragment="", query="").geturl()
        if clean != current_url:
            links.add(clean)
    return links

def crawl(start_url: str, company_name: str, max_depth: int = 3) -> list:
    all_branches, visited, queue = [], set(), [(start_url, 0)]

    while queue:
        url, depth = queue.pop(0)
        if url in visited or depth > max_depth:
            continue
        visited.add(url)
        soup, final_url = fetch_page(url)
        if not soup:
            continue

        branches = extract_branches(soup, final_url, company_name)
        all_branches.extend(branches)

        if depth < max_depth:
            for link in sorted(collect_links(soup, start_url, final_url)):
                if link not in visited:
                    queue.append((link, depth + 1))

        time.sleep(0.8)

    # 住所で重複排除
    seen, unique = set(), []
    for b in all_branches:
        addr = b.get("住所", "")
        if addr and addr not in seen:
            seen.add(addr)
            unique.append(b)
    return unique

def build_excel(branches: list, company_name: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "拠点一覧"

    DARK, BLUE, WHITE, LIGHT = "1F3864", "2E75B6", "FFFFFF", "EBF3FB"

    def thin():
        s = Side(style="thin", color="BBBBBB")
        return Border(left=s, right=s, top=s, bottom=s)

    # タイトル
    ws.merge_cells("A1:H1")
    c = ws.cell(row=1, column=1,
                value=f"{company_name}　全国拠点一覧　（取得日：{datetime.now().strftime('%Y年%m月%d日')}）")
    c.font = Font(name="Arial", bold=True, size=13, color=WHITE)
    c.fill = PatternFill("solid", start_color=DARK)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:H2")
    c2 = ws.cell(row=2, column=1, value=f"取得拠点数：{len(branches)}件")
    c2.font = Font(name="Arial", size=9, color="555555", italic=True)
    c2.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[2].height = 16

    # ヘッダー
    headers = ["企業名", "カテゴリ", "拠点名", "都道府県", "住所", "電話番号", "FAX", "出所URL"]
    ws.row_dimensions[3].height = 28
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = Font(name="Arial", bold=True, color=WHITE, size=10)
        c.fill = PatternFill("solid", start_color=BLUE)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin()

    # データ
    for i, b in enumerate(branches):
        r = i + 4
        bg = WHITE if i % 2 == 0 else LIGHT
        ws.row_dimensions[r].height = 36
        vals = [b.get(k, "") for k in ["企業名","カテゴリ","拠点名","都道府県","住所","電話番号","FAX","出所URL"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.fill = PatternFill("solid", start_color=bg)
            c.alignment = Alignment(
                horizontal="center" if j in [1,2,4] else "left",
                vertical="center", wrap_text=True)
            c.border = thin()

    for i, w in enumerate([16,14,20,8,50,14,14,50], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A4"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ── API ──────────────────────────────────────────────────
class ScrapeRequest(BaseModel):
    url: str
    company_name: str
    max_depth: int = 3

@app.get("/")
def root():
    return {"status": "ok", "message": "Branch Scraper API"}

@app.post("/api/scrape")
def scrape(req: ScrapeRequest):
    if not req.url.startswith("http"):
        raise HTTPException(status_code=400, detail="URLはhttpまたはhttpsで始めてください")
    branches = crawl(req.url, req.company_name, req.max_depth)
    return {"count": len(branches), "branches": branches}

@app.post("/api/scrape/excel")
def scrape_excel(req: ScrapeRequest):
    if not req.url.startswith("http"):
        raise HTTPException(status_code=400, detail="URLはhttpまたはhttpsで始めてください")
    branches = crawl(req.url, req.company_name, req.max_depth)
    if not branches:
        raise HTTPException(status_code=404, detail="拠点情報が取得できませんでした")
    excel_bytes = build_excel(branches, req.company_name)
    safe_name = re.sub(r'[\\/:*?"<>|]', '_', req.company_name)
    filename = f"{safe_name}_拠点リスト_{datetime.now().strftime('%Y%m%d')}.xlsx"
    return StreamingResponse(
        io.BytesIO(excel_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{filename}"}
    )
