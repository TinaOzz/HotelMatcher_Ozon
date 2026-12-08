import http.server
import json
import os
import re
import socketserver
import threading
import urllib.parse
import webbrowser
from concurrent.futures import ThreadPoolExecutor

import openpyxl
from openpyxl.styles import Font

from hotel_matcher_ozon import (
    BrowserOzonSearcher,
    MatchEngineOzon,
    OstrovokExtractor,
    _get_app_data_dir,
    _sanitize_excel_text,
    clean_accommodation_name,
    compare_addresses,
    compare_names,
    extract_cell_url,
    extract_house_numbers,
    normalize_text,
)


def get_review_json_path(excel_path):
    reviews_dir = os.path.join(_get_app_data_dir(), "reviews")
    os.makedirs(reviews_dir, exist_ok=True)
    base = os.path.basename(excel_path or "review.xlsx")
    safe_base = re.sub(r'[^A-Za-z0-9А-Яа-яЁё._\-]+', '_', base)
    return os.path.join(reviews_dir, f"{safe_base}.review.json")


def save_review_data(excel_path, items, meta=None):
    rpath = get_review_json_path(excel_path)
    payload = {
        "excel_path": os.path.abspath(excel_path),
        "meta": meta or {},
        "items": items,
    }
    tmp = rpath + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    os.replace(tmp, rpath)
    return rpath


def load_review_data(excel_path):
    rpath = get_review_json_path(excel_path)
    if not os.path.exists(rpath):
        return None
    try:
        with open(rpath, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("items"), list):
            for it in data["items"]:
                src_addr = it.get("ostrovok_address") or it.get("ostrovok_name") or ""
                h_src = extract_house_numbers(src_addr)
                clean_cands = []
                for c in (it.get("candidates") or []):
                    if (c.get("score") or 0) < 0.60:
                        continue
                    c_addr = c.get("address") or c.get("name") or ""
                    h_c = extract_house_numbers(c_addr)
                    if h_src and h_c and not (set(h_src) & set(h_c)):
                        continue
                    if it.get("ostrovok_address") and c.get("address") and compare_addresses(it["ostrovok_address"], c["address"]) < 0.30:
                        continue
                    clean_cands.append(c)
                it["candidates"] = clean_cands
            return data
    except Exception:
        pass
    return None


def clean_manual_ozon_url(raw_url):
    u = (raw_url or "").strip()
    if not u:
        return ""
    parsed = urllib.parse.urlparse(u)
    base = f"{parsed.scheme or 'https'}://{parsed.netloc or 'www.ozon.ru'}{parsed.path}"
    base = re.sub(r'/(reviews|photos|about)/?$', '/', base)
    if not base.endswith('/'):
        base += '/'
    qs = urllib.parse.parse_qs(parsed.query)
    city_id = (qs.get('cityOrRegionId') or [None])[0]
    hotel_id = (qs.get('hotelId') or [None])[0]
    params = ["Dlts=2"]
    if city_id:
        params.append(f"cityOrRegionId={city_id}")
    if hotel_id:
        params.append(f"hotelId={hotel_id}")
    if city_id or hotel_id:
        return f"{base}?{'&'.join(params)}"
    return base


def _detect_columns(ws):
    total_rows = ws.max_row
    total_cols = ws.max_column

    col_mid = None
    col_ostr = None
    col_ozon = None
    col_name = None
    col_addr = None
    col_comm = None
    has_header = False

    for c in range(1, total_cols + 1):
        val = str(ws.cell(1, c).value or '').strip().lower()
        if val in ('master_id', 'master id', 'mid', 'id'):
            col_mid = c
            has_header = True
        elif any(k in val for k in ('островок', 'ostrovok', 'ссылка на островок', 'url_ostrovok', 'link')):
            col_ostr = c
            has_header = True
        elif val in ('url_ozon', 'ozon_url', 'ozon', 'ссылка озон', 'ссылка на озон'):
            col_ozon = c
            has_header = True
        elif val in ('hotel_name', 'name', 'название', 'наименование'):
            col_name = c
            has_header = True
        elif val in ('fulladdress', 'full_address', 'address', 'адрес'):
            col_addr = c
            has_header = True
        elif val in ('comment', 'комментарий', 'статус', 'note'):
            col_comm = c
            has_header = True

    if not has_header:
        scan_limit = min(total_rows, 15)
        for c in range(1, total_cols + 1):
            for r in range(1, scan_limit + 1):
                cell_url = extract_cell_url(ws.cell(r, c))
                val_str = str(ws.cell(r, c).value or '').strip()
                if cell_url and 'ostrovok.ru' in cell_url and not col_ostr:
                    col_ostr = c
                elif cell_url and 'ozon.ru' in cell_url and not col_ozon:
                    col_ozon = c
                elif val_str.isdigit() and len(val_str) >= 5 and not col_mid:
                    col_mid = c
        if not col_ostr and not col_mid:
            col_ostr = 1
        start_row = 1
    else:
        start_row = 2

    next_col = total_cols + 1
    if not col_ozon:
        col_ozon = next_col
        next_col += 1
    if not col_name:
        col_name = next_col
        next_col += 1
    if not col_addr:
        col_addr = next_col
        next_col += 1
    if not col_comm:
        col_comm = next_col

    return {
        "start_row": start_row,
        "col_mid": col_mid,
        "col_ostr": col_ostr,
        "col_ozon": col_ozon,
        "col_name": col_name,
        "col_addr": col_addr,
        "col_comm": col_comm,
    }


def build_review_from_excel(excel_path, log_callback=None, max_workers=4):
    """
    Сканирует готовый Excel (например, со строками 'Нет на Ozon' или пустым url_ozon)
    и подгружает данные + фото с Островка для быстрой ручной проверки в Chrome.
    """
    log = log_callback or (lambda msg: None)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    cols = _detect_columns(ws)

    pending = []
    for r_idx in range(cols["start_row"], ws.max_row + 1):
        mid_val = str(ws.cell(r_idx, cols["col_mid"]).value or "").strip() if cols["col_mid"] else ""
        ostr_url = extract_cell_url(ws.cell(r_idx, cols["col_ostr"])) if cols["col_ostr"] else None
        if not mid_val and not ostr_url:
            continue
        comm_val = str(ws.cell(r_idx, cols["col_comm"]).value or "").strip()
        ozon_url = extract_cell_url(ws.cell(r_idx, cols["col_ozon"])) or str(ws.cell(r_idx, cols["col_ozon"]).value or "").strip()
        if comm_val.lower() == "копия":
            continue
        if "нет на ozon" in comm_val.lower() or not ozon_url:
            pending.append((r_idx, mid_val, ostr_url))

    if not pending:
        return [], cols

    log(f"🔎 Найдено {len(pending)} ненайденных строк для проверки в Chrome. Подгружаю фото Островка...")
    extractor = OstrovokExtractor()
    items = []
    try:
        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            futs = [
                (r_idx, mid_val, ostr_url, pool.submit(extractor.fetch_hotel_data, url=ostr_url, mid=mid_val))
                for r_idx, mid_val, ostr_url in pending
            ]
            for idx, (r_idx, mid_val, ostr_url, fut) in enumerate(futs, 1):
                try:
                    ostr_data = fut.result()
                except Exception:
                    ostr_data = None
                ostr_data = ostr_data or {}
                final_ostr_url = ostr_url or (f"https://ostrovok.ru/hotel/russia/moscow/mid{mid_val}/" if mid_val else "")
                items.append({
                    "row_idx": r_idx,
                    "mid": mid_val,
                    "status": "not_found",
                    "reason": "Нет на Ozon — ручная проверка",
                    "ostrovok_url": final_ostr_url,
                    "ostrovok_name": ostr_data.get("name") or f"MID {mid_val}",
                    "ostrovok_city": ostr_data.get("city") or "",
                    "ostrovok_address": ostr_data.get("address") or "",
                    "ostrovok_images": (ostr_data.get("images") or [])[:6],
                    "current_ozon_url": "",
                    "current_ozon_name": "",
                    "current_ozon_address": "",
                    "candidates": [],
                    "decision": "pending",
                })
                if idx % 10 == 0 or idx == len(futs):
                    log(f"  📥 Подгружено для проверки: {idx}/{len(futs)}")
    finally:
        extractor.close()

    save_review_data(excel_path, items, meta=cols)
    return items, cols


def apply_decision_to_excel(excel_path, row_idx, decision, ozon_url="", hotel_name="", full_address=""):
    """Атомарно записывает решение пользователя в конкретную строку Excel."""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    cols = _detect_columns(ws)
    blue_font = Font(name='Calibri', size=11, color="0000FF", underline="single")

    if decision == "match" and ozon_url:
        clean_u = clean_manual_ozon_url(ozon_url)
        cell_ozon = ws.cell(row_idx, cols["col_ozon"])
        cell_ozon.value = clean_u
        cell_ozon.hyperlink = clean_u
        cell_ozon.font = blue_font
        if hotel_name:
            ws.cell(row_idx, cols["col_name"], _sanitize_excel_text(hotel_name))
        if full_address:
            ws.cell(row_idx, cols["col_addr"], _sanitize_excel_text(full_address))
        ws.cell(row_idx, cols["col_comm"], "")
    elif decision == "not_found":
        cell_ozon = ws.cell(row_idx, cols["col_ozon"])
        cell_ozon.value = None
        cell_ozon.hyperlink = None
        ws.cell(row_idx, cols["col_name"], None)
        ws.cell(row_idx, cols["col_addr"], None)
        ws.cell(row_idx, cols["col_comm"], "Нет на Ozon")

    dir_n = os.path.dirname(os.path.abspath(excel_path)) or "."
    tmp_path = os.path.join(dir_n, f".~tmp_rev_{os.path.basename(excel_path)}")
    wb.save(tmp_path)
    os.replace(tmp_path, excel_path)


REVIEW_HTML = r"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Быстрая перепроверка — HotelMatcher Ozon</title>
<style>
  :root {
    --bg: #0b1120; --card: #111827; --border: #1e293b; --text: #f1f5f9;
    --muted: #94a3b8; --blue: #3b82f6; --green: #22c55e; --red: #ef4444; --amber: #f59e0b;
  }
  * { box-sizing: border-box; }
  body { margin: 0; font-family: "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); }
  .topbar {
    display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 12px;
    padding: 12px 20px; background: #0f172a; border-bottom: 1px solid var(--border); position: sticky; top: 0; z-index: 10;
  }
  .title { font-weight: 700; font-size: 16px; }
  .subtitle { color: var(--muted); font-size: 13px; margin-left: 10px; }
  .filters { display: flex; gap: 8px; }
  .pill {
    background: #1e293b; color: var(--text); border: 1px solid #334155; border-radius: 8px;
    padding: 6px 12px; font-size: 13px; cursor: pointer; font-weight: 600;
  }
  .pill.active { background: var(--blue); border-color: var(--blue); color: #fff; }
  .status-banner {
    display: flex; justify-content: space-between; align-items: center;
    padding: 10px 20px; background: #172554; border-bottom: 1px solid #1e3a8a; font-size: 14px;
  }
  .badge { padding: 3px 9px; border-radius: 6px; font-size: 12px; font-weight: 700; }
  .badge-nf { background: rgba(239,68,68,.2); color: #fca5a5; }
  .badge-unc { background: rgba(245,158,11,.2); color: #fcd34d; }
  .badge-ok { background: rgba(34,197,94,.2); color: #86efac; }
  .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; padding: 16px 20px 100px; max-width: 1560px; margin: 0 auto; }
  .panel { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px; }
  .panel-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; gap: 8px; }
  .panel-label { font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: .06em; color: var(--muted); }
  .hotel-name { font-size: 19px; font-weight: 700; margin: 4px 0 6px; line-height: 1.3; }
  .addr { font-size: 14px; color: #cbd5e1; margin-bottom: 10px; }
  .addr.match { color: #86efac; }
  .addr.diff { color: #fcd34d; }
  .ext-link {
    display: inline-block; color: #60a5fa; text-decoration: none; font-size: 13px; font-weight: 600;
    padding: 5px 10px; background: rgba(59,130,246,.12); border: 1px solid rgba(59,130,246,.3); border-radius: 7px;
  }
  .ext-link:hover { background: rgba(59,130,246,.22); }
  .photos { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; margin-top: 12px; }
  .photos img {
    width: 100%; height: 155px; object-fit: cover; border-radius: 8px; border: 1px solid var(--border);
    cursor: zoom-in; background: #0f172a;
  }
  .cand-tabs { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 10px; }
  .cand-tab {
    padding: 6px 11px; border-radius: 8px; border: 1px solid #334155; background: #1e293b;
    color: var(--text); font-size: 13px; font-weight: 600; cursor: pointer;
  }
  .cand-tab.active { background: #2563eb; border-color: #3b82f6; color: #fff; }
  .search-btns { display: flex; gap: 8px; flex-wrap: wrap; margin: 12px 0; }
  .manual-box {
    margin-top: 14px; padding: 12px; background: #0f172a; border: 1px solid #334155; border-radius: 10px;
  }
  .manual-box label { display: block; font-size: 12px; color: var(--muted); margin-bottom: 6px; font-weight: 600; }
  .manual-row { display: flex; gap: 8px; }
  input[type=text] {
    flex: 1; background: #1e293b; color: #fff; border: 1px solid #334155; border-radius: 8px;
    padding: 8px 10px; font-size: 13px; outline: none;
  }
  input[type=text]:focus { border-color: var(--blue); }
  .manual-sub { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-top: 8px; }
  .footer {
    position: fixed; bottom: 0; left: 0; right: 0; background: #0f172a; border-top: 1px solid var(--border);
    padding: 12px 20px; display: flex; justify-content: center; align-items: center; gap: 12px; z-index: 20;
  }
  .btn {
    border: none; border-radius: 9px; padding: 10px 18px; font-size: 14px; font-weight: 700; cursor: pointer;
    display: inline-flex; align-items: center; gap: 6px;
  }
  .btn:disabled { opacity: .45; cursor: not-allowed; }
  .btn-green { background: #16a34a; color: #fff; }
  .btn-green:hover:not(:disabled) { background: #15803d; }
  .btn-red { background: #dc2626; color: #fff; }
  .btn-red:hover:not(:disabled) { background: #b91c1c; }
  .btn-blue { background: #2563eb; color: #fff; }
  .btn-blue:hover:not(:disabled) { background: #1d4ed8; }
  .btn-gray { background: #1e293b; color: #e2e8f0; border: 1px solid #334155; }
  .btn-gray:hover:not(:disabled) { background: #334155; }
  .toast {
    position: fixed; top: 68px; right: 20px; background: #166534; color: #dcfce7;
    padding: 10px 16px; border-radius: 8px; font-weight: 600; font-size: 13px; display: none; z-index: 30;
  }
  .lightbox {
    position: fixed; inset: 0; background: rgba(0,0,0,.88); display: none; align-items: center; justify-content: center; z-index: 50; cursor: zoom-out;
  }
  .lightbox img { max-width: 92vw; max-height: 92vh; border-radius: 10px; }
  @media (max-width: 960px) { .grid { grid-template-columns: 1fr; } }
</style>
</head>
<body>
<div class="topbar">
  <div>
    <span class="title">🔍 Быстрая перепроверка — HotelMatcher Ozon</span>
    <span class="subtitle" id="fileLabel"></span>
  </div>
  <div class="filters">
    <button class="pill active" onclick="setFilter('pending', this)">Неразобранные (<span id="cntPending">0</span>)</button>
    <button class="pill" onclick="setFilter('not_found', this)">Нет на Ozon (<span id="cntNF">0</span>)</button>
    <button class="pill" onclick="setFilter('uncertain', this)">Спорные (<span id="cntUnc">0</span>)</button>
    <button class="pill" onclick="setFilter('all', this)">Все (<span id="cntAll">0</span>)</button>
  </div>
</div>

<div class="status-banner" id="statusBanner">
  <div id="rowInfo">Загрузка...</div>
  <div id="rowBadge"></div>
</div>

<div class="grid" id="mainGrid" style="display:none;">
  <div class="panel">
    <div class="panel-head">
      <span class="panel-label">Эталон — ОСТРОВОК</span>
      <a class="ext-link" id="ostrLink" target="_blank" rel="noopener">Открыть на Островке ↗</a>
    </div>
    <div class="hotel-name" id="ostrName"></div>
    <div class="addr" id="ostrAddr"></div>
    <div class="photos" id="ostrPhotos"></div>
  </div>

  <div class="panel">
    <div class="panel-head">
      <span class="panel-label">Кандидат — OZON TRAVEL</span>
      <a class="ext-link" id="ozonLink" target="_blank" rel="noopener" style="display:none;">Открыть на Ozon ↗</a>
    </div>
    <div class="cand-tabs" id="candTabs"></div>
    <div id="candBody"></div>

    <div class="search-btns" id="searchBtns"></div>

    <div class="manual-box">
      <label>Если нашёл(а) вручную — вставь ссылку с Ozon Travel (очистится и запишется в Excel):</label>
      <div class="manual-row">
        <input type="text" id="manualUrl" placeholder="https://www.ozon.ru/travel/hotels/product/...?Dlts=2&cityOrRegionId=...&hotelId=...">
        <button class="btn btn-blue" onclick="applyManual()">Применить ссылку</button>
      </div>
      <div class="manual-sub">
        <input type="text" id="manualName" placeholder="Название на Ozon (необязательно)">
        <input type="text" id="manualAddr" placeholder="Адрес на Ozon (необязательно)">
      </div>
    </div>
  </div>
</div>

<div class="footer">
  <button class="btn btn-gray" onclick="move(-1)">← Назад</button>
  <button class="btn btn-green" id="btnAccept" onclick="acceptCandidate()">✔ Подходит этот вариант (Enter)</button>
  <button class="btn btn-red" onclick="markNotFound()">✖ Нет на Ozon (N)</button>
  <button class="btn btn-gray" onclick="move(1)">Пропустить →</button>
</div>

<div class="toast" id="toast">Сохранено в Excel ✔</div>
<div class="lightbox" id="lightbox" onclick="this.style.display='none'"><img id="lightboxImg"></div>

<script>
let allItems = [];
let filtered = [];
let filterMode = 'pending';
let curIdx = 0;
let candIdx = 0;

function showToast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.style.display = 'block';
  setTimeout(() => t.style.display = 'none', 1600);
}

function openImg(src) {
  document.getElementById('lightboxImg').src = src;
  document.getElementById('lightbox').style.display = 'flex';
}

async function init() {
  const resp = await fetch('/api/items');
  const data = await resp.json();
  document.getElementById('fileLabel').textContent = data.excel_name || '';
  allItems = data.items || [];
  updateCounts();
  applyFilter();
}

function updateCounts() {
  document.getElementById('cntPending').textContent = allItems.filter(x => x.decision === 'pending').length;
  document.getElementById('cntNF').textContent = allItems.filter(x => x.status === 'not_found').length;
  document.getElementById('cntUnc').textContent = allItems.filter(x => x.status === 'uncertain').length;
  document.getElementById('cntAll').textContent = allItems.length;
}

function setFilter(mode, btn) {
  filterMode = mode;
  document.querySelectorAll('.pill').forEach(p => p.classList.remove('active'));
  if (btn) btn.classList.add('active');
  curIdx = 0;
  applyFilter();
}

function applyFilter() {
  if (filterMode === 'pending') filtered = allItems.filter(x => x.decision === 'pending');
  else if (filterMode === 'not_found') filtered = allItems.filter(x => x.status === 'not_found');
  else if (filterMode === 'uncertain') filtered = allItems.filter(x => x.status === 'uncertain');
  else filtered = allItems.slice();

  if (curIdx >= filtered.length) curIdx = Math.max(0, filtered.length - 1);
  render();
}

function move(delta) {
  if (!filtered.length) return;
  curIdx = Math.max(0, Math.min(filtered.length - 1, curIdx + delta));
  candIdx = 0;
  render();
}

function render() {
  const grid = document.getElementById('mainGrid');
  if (!filtered.length) {
    grid.style.display = 'none';
    document.getElementById('rowInfo').textContent = '🎉 Все выбранные строки проверены! Можно закрыть вкладку и открыть Excel.';
    document.getElementById('rowBadge').innerHTML = '';
    document.getElementById('btnAccept').disabled = true;
    return;
  }
  grid.style.display = 'grid';
  const item = filtered[curIdx];
  document.getElementById('rowInfo').textContent = `Карточка ${curIdx + 1} из ${filtered.length} • Строка Excel №${item.row_idx} • MID: ${item.mid || '—'} • ${item.reason || ''}`;
  let badgeHtml = item.status === 'uncertain'
    ? '<span class="badge badge-unc">Спорный матч</span>'
    : '<span class="badge badge-nf">Нет на Ozon</span>';
  if (item.decision === 'match') badgeHtml += ' <span class="badge badge-ok">Подтверждено ✔</span>';
  document.getElementById('rowBadge').innerHTML = badgeHtml;

  document.getElementById('ostrName').textContent = item.ostrovok_name || '';
  document.getElementById('ostrAddr').textContent = [item.ostrovok_city, item.ostrovok_address].filter(Boolean).join(' • ');
  document.getElementById('ostrLink').href = item.ostrovok_url || '#';
  document.getElementById('ostrPhotos').innerHTML = (item.ostrovok_images || []).map(u => `<img src="${u}" onclick="openImg('${u}')" loading="lazy">`).join('') || '<div style="color:#94a3b8;font-size:13px;">Фото не загружены</div>';

  // Кнопки быстрого ручного поиска
  const qOzon = encodeURIComponent(`${item.ostrovok_name || ''} ${item.ostrovok_city || ''} ozon.ru/travel`.trim());
  const addrClean = (item.ostrovok_address || '').replace(/\b(ул\.?|улица|пр-т|проспект|пер\.?|переулок|д\.?|дом)\b/gi, ' ').replace(/\s+/g, ' ').trim();
  const qAddr = encodeURIComponent(`${addrClean} ${item.ostrovok_city || ''} ozon.ru/travel`.trim());
  document.getElementById('searchBtns').innerHTML = `
    <button class="ext-link" style="cursor:pointer;" onclick="openOzonByName()">🏨 Поиск на Озон по названию</button>
    <a class="ext-link" target="_blank" rel="noopener" href="https://go.mail.ru/search?q=${qAddr}">📍 По адресу (Mail.ru)</a>
    <a class="ext-link" target="_blank" rel="noopener" href="https://go.mail.ru/search?q=${qOzon}">🔎 По названию (Mail.ru)</a>
    <a class="ext-link" target="_blank" rel="noopener" href="https://www.google.com/search?q=${qOzon}">🔎 Google</a>
    <a class="ext-link" target="_blank" rel="noopener" href="https://ya.ru/search/?text=${qOzon}">🔎 Яндекс</a>
    <button class="btn btn-blue" id="btnAutoSearch" style="padding:5px 12px;font-size:13px;" onclick="searchRowNow()">⚡ Подобрать (Ozon + Mail.ru)</button>
  `;

  document.getElementById('manualUrl').value = item.current_ozon_url || '';
  document.getElementById('manualName').value = '';
  document.getElementById('manualAddr').value = '';

  const cands = item.candidates || [];
  if (candIdx >= cands.length) candIdx = 0;

  const tabsEl = document.getElementById('candTabs');
  const bodyEl = document.getElementById('candBody');
  const ozLink = document.getElementById('ozonLink');
  const btnAccept = document.getElementById('btnAccept');

  if (!cands.length) {
    tabsEl.innerHTML = '';
    bodyEl.innerHTML = '<div style="color:#94a3b8;padding:12px 0;font-size:14px;">Варианты с вероятностью > 60% и подходящим адресом не найдены. Используй кнопки поиска ниже и вставь найденную ссылку Ozon.</div>';
    ozLink.style.display = 'none';
    btnAccept.disabled = true;
  } else {
    tabsEl.innerHTML = cands.map((c, i) => `
      <button class="cand-tab ${i === candIdx ? 'active' : ''}" onclick="candIdx=${i};render();">
        Вариант ${i + 1} (${Math.round((c.score || 0) * 100)}%)
      </button>
    `).join('');
    const c = cands[candIdx];
    ozLink.style.display = 'inline-block';
    ozLink.href = c.url || '#';
    btnAccept.disabled = false;
    bodyEl.innerHTML = `
      <div class="hotel-name">${c.name || '(без названия)'}</div>
      <div class="addr">${c.address || '(адрес не указан)'}</div>
      <div style="font-size:12px;color:#94a3b8;">${c.reason || ''}</div>
      <div class="photos">${(c.images || []).map(u => `<img src="${u}" onclick="openImg('${u}')" loading="lazy">`).join('') || '<div style="color:#94a3b8;font-size:13px;">Нет фото на Ozon</div>'}</div>
    `;
  }
}

async function sendDecision(payload) {
  const resp = await fetch('/api/decide', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(payload)
  });
  const res = await resp.json();
  if (!res.ok) {
    alert('Ошибка сохранения в Excel: ' + (res.error || 'неизвестно') + '\nЗакройте Excel, если файл открыт в нём, и повторите.');
    return false;
  }
  return true;
}

async function acceptCandidate() {
  if (!filtered.length) return;
  const item = filtered[curIdx];
  const c = (item.candidates || [])[candIdx];
  if (!c) return;
  const ok = await sendDecision({
    row_idx: item.row_idx, decision: 'match',
    ozon_url: c.url, hotel_name: c.name || '', full_address: c.address || ''
  });
  if (ok) {
    item.decision = 'match';
    item.current_ozon_url = c.url;
    showToast('Матч сохранён в Excel ✔');
    updateCounts();
    if (filterMode === 'pending') applyFilter(); else move(1);
  }
}

async function markNotFound() {
  if (!filtered.length) return;
  const item = filtered[curIdx];
  const ok = await sendDecision({row_idx: item.row_idx, decision: 'not_found'});
  if (ok) {
    item.decision = 'not_found';
    showToast('Помечено «Нет на Ozon» ✔');
    updateCounts();
    if (filterMode === 'pending') applyFilter(); else move(1);
  }
}

async function applyManual() {
  if (!filtered.length) return;
  const item = filtered[curIdx];
  const url = document.getElementById('manualUrl').value.trim();
  if (!url || !url.includes('ozon.ru')) {
    alert('Вставьте корректную ссылку с ozon.ru/travel/hotels/...');
    return;
  }
  const name = document.getElementById('manualName').value.trim();
  const addr = document.getElementById('manualAddr').value.trim();
  const btn = event && event.target && event.target.tagName === 'BUTTON' ? event.target : null;
  if (btn) { btn.disabled = true; btn.textContent = '⏳ Загружаю данные...'; }
  const ok = await sendDecision({
    row_idx: item.row_idx, decision: 'match',
    ozon_url: url, hotel_name: name, full_address: addr
  });
  if (btn) { btn.disabled = false; btn.textContent = 'Применить ссылку'; }
  if (ok) {
    item.decision = 'match';
    item.current_ozon_url = url;
    showToast('Ссылка, название и адрес сохранены в Excel ✔');
    updateCounts();
    if (filterMode === 'pending') applyFilter(); else move(1);
  }
}

async function openOzonByName() {
  if (!filtered.length) return;
  const item = filtered[curIdx];
  const fullName = (item.ostrovok_name || '').trim();
  if (fullName) {
    try {
      await navigator.clipboard.writeText(fullName);
    } catch {
      const ta = document.createElement('textarea');
      ta.value = fullName;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
    }
    showToast(`📋 Скопировано: «${fullName.slice(0, 40)}» — вставьте (Ctrl+V) в поиск Ozon`);
  }
  window.open('https://www.ozon.ru/travel/hotels/', '_blank', 'noopener');
}

async function searchRowNow() {
  if (!filtered.length) return;
  const item = filtered[curIdx];
  const btn = document.getElementById('btnAutoSearch');
  if (btn) { btn.disabled = true; btn.textContent = '⏳ Ищу на Mail.ru и Ozon, сверяю фото...'; }
  try {
    const resp = await fetch('/api/search_row', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({row_idx: item.row_idx})
    });
    const data = await resp.json();
    if (!data.ok) {
      alert('Ошибка автопоиска: ' + (data.error || 'неизвестно'));
    } else {
      item.candidates = data.candidates || [];
      candIdx = 0;
      render();
      showToast(`Найдено вариантов: ${item.candidates.length}`);
    }
  } catch (e) {
    alert('Ошибка связи с локальным сервером: ' + e);
  } finally {
    const b2 = document.getElementById('btnAutoSearch');
    if (b2) { b2.disabled = false; b2.textContent = '⚡ Подобрать (Ozon + Mail.ru)'; }
  }
}

document.addEventListener('keydown', (e) => {
  if (e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA')) {
    if (e.key === 'Enter' && e.target.id === 'manualUrl') applyManual();
    return;
  }
  if (e.key === 'Enter') { e.preventDefault(); acceptCandidate(); }
  else if (e.key === 'ArrowRight') {
    const cands = (filtered[curIdx] || {}).candidates || [];
    if (candIdx + 1 < cands.length) { candIdx++; render(); } else move(1);
  }
  else if (e.key === 'ArrowLeft') move(-1);
  else if (e.key.toLowerCase() === 'n' || e.key === 'т') markNotFound();
});

init();
</script>
</body>
</html>
"""


class ReviewServerManager:
    def __init__(self):
        self._server = None
        self._thread = None
        self._lock = threading.Lock()
        self._browser_lock = threading.Lock()
        self._searcher = None
        self._matcher = None
        self.excel_path = None
        self.items = []

    def _get_engine(self):
        if self._searcher is None:
            self._searcher = BrowserOzonSearcher()
        if not self._searcher.start():
            raise RuntimeError("Не удалось запустить Chrome для поиска Ozon")
        if self._matcher is None:
            self._matcher = MatchEngineOzon(self._searcher)
        return self._searcher, self._matcher

    def search_candidates_for_item(self, item):
        """Ищет кандидатов по адресу и названию через Mail.ru + DDG и сверяет фото с Островком."""
        with self._browser_lock:
            bs, matcher = self._get_engine()
            name = item.get('ostrovok_name') or ''
            city = item.get('ostrovok_city') or ''
            addr = item.get('ostrovok_address') or ''
            ostr_data = {
                'name': name,
                'city': city,
                'address': addr,
                'images': item.get('ostrovok_images') or [],
            }

            short_addr = ''
            if addr:
                ac = re.sub(r'^(?:россия|russia|г\.|город)\s*,?\s*', '', addr, flags=re.I)
                ac = re.sub(r'\b(?:ул\.?|улица|пр-т|пр\.?|проспект|пер\.?|переулок|б-р|бульвар|д\.?|дом|корп\.?|к\.)\b', ' ', ac, flags=re.I)
                ac = re.sub(r'\b[А-ЯЁ]\.', ' ', ac)
                words = [w.strip('.,') for w in ac.split() if len(w.strip('.,')) >= 2 and w.strip('.,').lower() != city.lower()]
                short_addr = ' '.join(words[:3])

            cands = []
            seen = set()

            # 0. Прямой поиск на Ozon Travel по связке адрес + название + город (автокомплит Ozon)
            short_n = clean_accommodation_name(name)
            try:
                if 'ozon.ru/travel/hotels' not in (bs.page.url or ''):
                    bs.page.goto('https://www.ozon.ru/travel/hotels/', timeout=14000, wait_until='domcontentloaded')
                    bs.page.wait_for_timeout(1100)
                oz_queries = []
                for q in [
                    f"{short_n or name} {short_addr} {city}".strip(),
                    f"{name} {city}".strip(),
                    f"{short_addr} {city}".strip(),
                    name,
                ]:
                    qs = re.sub(r'\s+', ' ', (q or '').strip())
                    if qs and len(qs) >= 3 and qs.lower() not in [x.lower() for x in oz_queries]:
                        oz_queries.append(qs)
                ac_items = bs.page.evaluate("""async (queries) => {
                    const out = [];
                    for (const q of queries.slice(0, 4)) {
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
                h_src = extract_house_numbers(addr or name)
                for it in ac_items:
                    if it['id'] in by_id:
                        continue
                    s_name = compare_names(name, it['name'])
                    s_addr = compare_addresses(addr, it['sub']) if addr else 0.0
                    s_city = 0.25 if (city_norm and city_norm in normalize_text(it['sub'])) else 0.0
                    h_cand = extract_house_numbers(it['sub'] or it['name'])
                    if h_src and h_cand and not (set(h_src) & set(h_cand)):
                        continue
                    if s_name < 0.30 and s_addr < 0.45:
                        continue
                    it['_rank'] = s_name + s_addr + s_city
                    by_id[it['id']] = it
                picked = sorted(by_id.values(), key=lambda x: x['_rank'], reverse=True)[:2]
                for it in picked:
                    try:
                        bs.page.goto('https://www.ozon.ru/travel/hotels/', timeout=14000, wait_until='domcontentloaded')
                        bs.page.wait_for_timeout(1000)
                        inp = bs.page.locator('input[class*="travel_"]').first
                        inp.click()
                        bs.page.keyboard.type(it['q'], delay=15)
                        bs.page.wait_for_timeout(1100)
                        loc = bs.page.get_by_text(it['name'], exact=True).first
                        if not loc.is_visible(timeout=1000):
                            loc = bs.page.get_by_text(it['name'][:28]).first
                        if loc.is_visible(timeout=800):
                            loc.click()
                            bs.page.wait_for_timeout(200)
                            bs.page.keyboard.press('Escape')
                            bs.page.wait_for_timeout(150)
                            bs.page.get_by_role('button', name='Найти').first.click(force=True)
                            try:
                                bs.page.wait_for_url('**/travel/hotels/product/**', timeout=4000)
                            except Exception:
                                bs.page.wait_for_timeout(1200)
                            if '/travel/hotels/product/' in (bs.page.url or ''):
                                cu = bs._build_full_ozon_url(bs.page.url, city_id=it['cityId'], hotel_id=it['id'])
                                if cu not in seen:
                                    seen.add(cu)
                                    cands.append({'url': cu, 'name': it['name'], 'location': it['sub'], 'snippet': it['sub'], 'source': 'ozon_direct'})
                    except Exception:
                        pass
            except Exception:
                pass

            # 1. Mail.ru строго по связке адрес + название + город
            for it in bs.search_mailru(name, city=city, address=addr, seen=seen, max_queries=2):
                cands.append(it)

            # 2. Добор из обычного поиска DDG/Yahoo если мало
            if len(cands) < 3:
                for it in bs.search_candidates(name, city=city, address=addr):
                    cu = it.get('url')
                    if cu and cu not in seen:
                        seen.add(cu)
                        cands.append(it)

            evaluated = []
            h_src = extract_house_numbers(addr or name)
            for cand in cands[:5]:
                is_match, score, details, reason = matcher.evaluate_match(ostr_data, cand)
                # Показываем варианты с вероятностью > 60% и без конфликта адреса/дома
                if details and not details.get('is_404') and (is_match or score >= 0.60):
                    h_c = extract_house_numbers(details.get('address') or details.get('name') or '')
                    if h_src and h_c and not (set(h_src) & set(h_c)):
                        continue
                    if addr and details.get('address') and compare_addresses(addr, details['address']) < 0.30:
                        continue
                    evaluated.append({
                        'url': details.get('url') or cand.get('url', ''),
                        'name': details.get('name') or cand.get('name', ''),
                        'address': details.get('address') or cand.get('location', ''),
                        'images': (details.get('images') or [])[:6],
                        'score': round(float(score or 0.0), 3),
                        'reason': reason or '',
                    })
            evaluated.sort(key=lambda x: x.get('score', 0), reverse=True)
            return evaluated[:4]

    def fetch_ozon_details_for_manual(self, raw_url):
        clean_u = clean_manual_ozon_url(raw_url)
        with self._browser_lock:
            bs, _ = self._get_engine()
            return bs.extract_ozon_page_details(clean_u)

    def stop(self):
        if self._server:
            try:
                self._server.shutdown()
                self._server.server_close()
            except Exception:
                pass
            self._server = None
            self._thread = None
        with self._browser_lock:
            if self._matcher:
                try:
                    self._matcher.close()
                except Exception:
                    pass
                self._matcher = None
            if self._searcher:
                try:
                    self._searcher.close()
                except Exception:
                    pass
                self._searcher = None

    def start_and_open(self, excel_path, items):
        self.stop()
        self.excel_path = excel_path
        self.items = items
        manager = self

        class Handler(http.server.BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def do_GET(self):
                if self.path == '/' or self.path.startswith('/?'):
                    body = REVIEW_HTML.encode('utf-8')
                    self.send_response(200)
                    self.send_header('Content-Type', 'text/html; charset=utf-8')
                    self.send_header('Content-Length', str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                elif self.path == '/api/items':
                    payload = json.dumps({
                        'excel_name': os.path.basename(manager.excel_path or ''),
                        'items': manager.items,
                    }, ensure_ascii=False).encode('utf-8')
                    self.send_response(200)
                    self.send_header('Content-Type', 'application/json; charset=utf-8')
                    self.send_header('Content-Length', str(len(payload)))
                    self.end_headers()
                    self.wfile.write(payload)
                else:
                    self.send_response(404)
                    self.end_headers()

            def do_POST(self):
                if self.path == '/api/search_row':
                    try:
                        length = int(self.headers.get('Content-Length', '0'))
                        data = json.loads(self.rfile.read(length).decode('utf-8'))
                        row_idx = int(data['row_idx'])
                        target_item = next((it for it in manager.items if it.get('row_idx') == row_idx), None)
                        if not target_item:
                            raise ValueError(f"Строка {row_idx} не найдена")
                        cands = manager.search_candidates_for_item(target_item)
                        with manager._lock:
                            target_item['candidates'] = cands
                            save_review_data(manager.excel_path, manager.items)
                        resp = json.dumps({'ok': True, 'candidates': cands}, ensure_ascii=False).encode('utf-8')
                    except Exception as e:
                        resp = json.dumps({'ok': False, 'error': str(e)}, ensure_ascii=False).encode('utf-8')
                    self.send_response(200)
                    self.send_header('Content-Type', 'application/json; charset=utf-8')
                    self.send_header('Content-Length', str(len(resp)))
                    self.end_headers()
                    self.wfile.write(resp)
                elif self.path == '/api/decide':
                    try:
                        length = int(self.headers.get('Content-Length', '0'))
                        raw = self.rfile.read(length).decode('utf-8')
                        data = json.loads(raw)
                        row_idx = int(data['row_idx'])
                        decision = data['decision']
                        oz_url = data.get('ozon_url', '')
                        h_name = data.get('hotel_name', '')
                        f_addr = data.get('full_address', '')

                        if decision == 'match' and oz_url and (not h_name or not f_addr or 'hotelId=' not in oz_url):
                            try:
                                det = manager.fetch_ozon_details_for_manual(oz_url)
                                if det and not det.get('is_404'):
                                    oz_url = det.get('url') or oz_url
                                    h_name = h_name or det.get('name', '')
                                    f_addr = f_addr or det.get('address', '')
                            except Exception:
                                pass

                        with manager._lock:
                            apply_decision_to_excel(
                                manager.excel_path,
                                row_idx,
                                decision,
                                ozon_url=oz_url,
                                hotel_name=h_name,
                                full_address=f_addr,
                            )
                            for it in manager.items:
                                if it.get('row_idx') == row_idx:
                                    it['decision'] = decision
                                    if decision == 'match':
                                        it['current_ozon_url'] = clean_manual_ozon_url(oz_url)
                                    break
                            save_review_data(manager.excel_path, manager.items)
                        resp = json.dumps({'ok': True}).encode('utf-8')
                        self.send_response(200)
                    except Exception as e:
                        resp = json.dumps({'ok': False, 'error': str(e)}).encode('utf-8')
                        self.send_response(200)
                    self.send_header('Content-Type', 'application/json; charset=utf-8')
                    self.send_header('Content-Length', str(len(resp)))
                    self.end_headers()
                    self.wfile.write(resp)
                else:
                    self.send_response(404)
                    self.end_headers()

        class ThreadingHTTPServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
            daemon_threads = True

        self._server = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
        port = self._server.server_address[1]
        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)
        self._thread.start()
        url = f"http://127.0.0.1:{port}/"
        webbrowser.open(url)
        return url
