"""
興櫃處置預警系統 — Playwright 自動爬蟲更新
用法: python scrape_tpex.py
每次執行會從 TPEx 爬取最近30天的注意/處置資料並更新 HTML
"""
import json, re, os
from datetime import datetime, timedelta
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
HTML_FILE = os.path.join(SCRIPT_DIR, '興櫃處置預警系統.html')
IND_FILE = os.path.join(SCRIPT_DIR, 'industry_map.json')

def roc(dt):
    return f"{dt.year-1911}/{dt.month}/{dt.day}"

def west(dt):
    return f"{dt.year}/{dt.month:02d}/{dt.day:02d}"

def _is_query_resp(r):
    # 櫃買查詢表格用 $.post 打 /bulletin/attentionEsb、/bulletin/disposalEsb
    return "/bulletin/" in r.url and r.request.method == "POST"

def open_query_page(page, url, tries=3, wait_s=30):
    """開櫃買查詢頁。2026-12-11 改:原本 wait_until="networkidle"+30 秒,櫃買頁有長連線,
    networkidle 常等不到 → 12/05、12/09 整次更新逾時失敗。改成等 DOM 載完,
    並等頁面自己載入時送出的那次預設查詢回來(不等的話,它可能晚於我們的查詢回來,把表格蓋成預設資料)。
    逾時 60 秒,失敗等 30 秒重試,最多 3 次。"""
    for i in range(1, tries + 1):
        try:
            navigated = False
            try:
                with page.expect_response(_is_query_resp, timeout=45000):
                    page.goto(url, wait_until="domcontentloaded", timeout=60000)
                    navigated = True
            except PWTimeout:
                if not navigated:
                    raise
                print("  (頁面沒有送出預設查詢,直接繼續)")
            page.wait_for_selector('input[name="startDate"]', state="attached", timeout=30000)
            page.wait_for_function("() => typeof window.jQuery === 'function'", timeout=30000)
            page.wait_for_timeout(1000)
            return
        except Exception as e:
            print(f"  開頁失敗 第 {i}/{tries} 次: {type(e).__name__}: {str(e)[:160]}")
            if i == tries:
                raise
            page.wait_for_timeout(wait_s * 1000)

def click_query(page):
    """按「查詢」並等這次查詢的回應回來(取代原本固定等 4 秒,慢的時候會讀到上一次的表格)"""
    with page.expect_response(_is_query_resp, timeout=60000):
        page.click('button:has-text("查詢")')
    page.wait_for_timeout(1000)   # 回應到了,留一點時間給頁面畫表格

def roc_year(date_str, default):
    """'115/12/10' 或 '2026/12/10' → 西元年;解析不了就用 default"""
    m = re.match(r'\s*(\d{2,4})/\d{1,2}/\d{1,2}', date_str or '')
    if not m:
        return default
    y = int(m.group(1))
    return y + 1911 if y < 1911 else y

def norm_period(s):
    """櫃買處置期間 '115/12/24~115/12/30'（或西元、或中間有空白/「至」）→ 民國 'YYY/MM/DD~YYY/MM/DD'。
    抓不到兩個日期就回 None（頁面會改用推算）。"""
    ds = re.findall(r'(\d{2,4})/(\d{1,2})/(\d{1,2})', s or '')
    if len(ds) != 2:
        return None
    out = []
    for y, m, d in ds:
        y = int(y)
        if y >= 1911:
            y -= 1911
        out.append(f"{y}/{int(m):02d}/{int(d):02d}")
    return '~'.join(out)

def set_dates_and_query(page, start_dt, end_dt):
    """設定日期並查詢，回傳表格資料"""
    page.evaluate(f'''() => {{
        const s = document.querySelector('input[name="startDate"]');
        const e = document.querySelector('input[name="endDate"]');
        jQuery(s).data('value', '{west(start_dt)}');
        jQuery(e).data('value', '{west(end_dt)}');
        s.removeAttribute('readonly'); e.removeAttribute('readonly');
        s.value = '{roc(start_dt)}'; e.value = '{roc(end_dt)}';
        document.querySelectorAll('form')[2].querySelectorAll('input[name="type"]').forEach(r => {{ if (r.value === 'all') r.checked = true; }});
    }}''')
    click_query(page)

    return page.evaluate(r'''() => {
        const table = document.querySelector('table');
        if (!table) return [];
        let data = [];
        table.querySelectorAll('tr').forEach((r, i) => {
            if (i === 0) return;
            const c = r.querySelectorAll('td');
            if (c.length < 6) return;
            const code = c[1].textContent.trim();
            if (!/^\d{4}$/.test(code)) return;
            const info = c[4].textContent;
            let clauses = [];
            if (info.includes('第一款')) clauses.push('1');
            if (info.includes('第二款')) clauses.push('2');
            if (info.includes('第三款')) clauses.push('3');
            if (info.includes('第四款')) clauses.push('4');
            data.push({
                code, name: c[2].textContent.trim(),
                date: c[5].textContent.trim(), clauses,
                price: parseFloat(c[6]?.textContent?.trim()) || 0
            });
        });
        return data;
    }''')

def query_with_retry(page, url, start_dt, end_dt, tries=3, wait_s=30):
    """查詢一段日期,逾時就等 30 秒、重開頁面再查,最多 3 次。
    2026-12-21:#189 開頁時預設查詢沒回、接著按查詢也 60 秒沒回應 → 整班失敗(12/11 只有開頁有重試)。"""
    for i in range(1, tries + 1):
        try:
            return set_dates_and_query(page, start_dt, end_dt)
        except PWTimeout as e:
            print(f"  查詢逾時 {roc(start_dt)}~{roc(end_dt)} 第 {i}/{tries} 次: {str(e)[:120]}")
            if i == tries:
                raise
            page.wait_for_timeout(wait_s * 1000)
            open_query_page(page, url)

def scrape_all(page, url, start_dt, end_dt):
    """分批爬取日期範圍內所有資料"""
    open_query_page(page, url)

    all_records = []
    seen = set()
    d = start_dt
    while d <= end_dt:
        d_end = min(d + timedelta(days=1), end_dt)
        batch = query_with_retry(page, url, d, d_end)
        for r in batch:
            key = f"{r['code']}_{r['date']}"
            if key not in seen:
                seen.add(key)
                all_records.append(r)
        n = len(batch)
        print(f"    {roc(d)}~{roc(d_end)}: {n} 筆")
        d = d_end + timedelta(days=1)
        while d.weekday() >= 5 and d <= end_dt:
            d += timedelta(days=1)

    return all_records

def scrape_disposal(page, start_dt, end_dt, tries=3, wait_s=30):
    """爬取處置資料;逾時等 30 秒重開頁面再查,最多 3 次"""
    for i in range(1, tries + 1):
        try:
            return _scrape_disposal_once(page, start_dt, end_dt)
        except PWTimeout as e:
            print(f"  處置查詢逾時 第 {i}/{tries} 次: {str(e)[:120]}")
            if i == tries:
                raise
            page.wait_for_timeout(wait_s * 1000)

def _scrape_disposal_once(page, start_dt, end_dt):
    open_query_page(page, "https://www.tpex.org.tw/zh-tw/announce/market/esb-disposal.html")

    page.evaluate(f'''() => {{
        const s = document.querySelector('input[name="startDate"]');
        const e = document.querySelector('input[name="endDate"]');
        jQuery(s).data('value', '{west(start_dt)}');
        jQuery(e).data('value', '{west(end_dt)}');
        s.removeAttribute('readonly'); e.removeAttribute('readonly');
        s.value = '{roc(start_dt)}'; e.value = '{roc(end_dt)}';
        document.querySelectorAll('form')[2].querySelectorAll('input[name="type"]').forEach(r => {{ if (r.value === 'all') r.checked = true; }});
    }}''')
    click_query(page)

    return page.evaluate(r'''() => {
        const table = document.querySelector('table');
        if (!table) return [];
        let data = [];
        table.querySelectorAll('tr').forEach((r, i) => {
            if (i === 0) return;
            const c = r.querySelectorAll('td');
            if (c.length < 6 || !c[2].textContent.trim()) return;
            const code = c[2].textContent.trim();
            if (!/^\d{4}$/.test(code)) return;
            data.push({
                code, name: c[3].textContent.trim(),
                date: c[1].textContent.trim(),
                period: c[5].textContent.trim(),
                reason: c[6]?.textContent?.trim() || ''
            });
        });
        return data;
    }''')

def normalize_tl(data):
    """時間軸日期統一成 YYYY/MM/DD（2026-12 以前存的是 MM/DD，跨年後排序和視窗會錯）。
    舊的 MM/DD 以資料日期 data['date'] 推年份：不晚於資料日期的月日算同一年，否則算前一年。
    可以重複跑；最新注意日 latest 和觸發條款 conds 順便校正成時間軸裡最晚那一天。"""
    try:
        asof = datetime.strptime(data.get('date') or '', '%Y/%m/%d')
    except ValueError:
        asof = datetime.now()
    asof_md = asof.strftime('%m/%d')
    fixed = 0
    for s in data['stocks']:
        for t in s['tl']:
            d = t['d']
            if len(d) == 5:
                t['d'] = f"{asof.year if d <= asof_md else asof.year - 1}/{d}"
                fixed += 1
        # 同一天只留一筆（舊資料理論上沒有重複，保險）
        seen, tl = set(), []
        for t in sorted(s['tl'], key=lambda x: x['d']):
            if t['d'] not in seen:
                seen.add(t['d']); tl.append(t)
        s['tl'] = tl
        s['n30'] = len(tl)
        if tl and tl[-1]['d'] >= s.get('latest', ''):
            s['latest'] = tl[-1]['d']
            s['conds'] = tl[-1]['c']
    return fixed

# 2026-12-27 ESB-2：頁面算 rA/rB 的錨點。DATA.date 是執行日（GHA 是 UTC），白天跑（排程延遲、手動觸發）
# 當天公告還沒出，拿它當錨點會把所有連續天數歸零。這裡用台北時間：18:00 前算到前一個營業日；
# 若已抓到更晚的注意公告，以公告日為準。休市日只維護一份：讀頁面裡的 MARKET_HOLIDAYS。
def data_through(html, attn_latest=''):
    m = re.search(r'MARKET_HOLIDAYS = new Set\(\[(.*?)\]\)', html, re.S)
    hol = set(re.findall(r"'(\d{4}-\d{2}-\d{2})'", m.group(1))) if m else set()
    now_tw = datetime.utcnow() + timedelta(hours=8)
    d = now_tw.date()
    if now_tw.hour < 18:
        d -= timedelta(days=1)
    while d.weekday() >= 5 or d.strftime('%Y-%m-%d') in hol:
        d -= timedelta(days=1)
    return max(d.strftime('%Y/%m/%d'), attn_latest or '')

# 2026-12-28 ESB-8/SHELL-2：n30 以前是「時間軸全部筆數」（從 3 月累積），名稱卻叫 30 日。
# 改成真的只算資料日（data_through）往回 30 個日曆日內的注意次數；merge 每次都重算，舊值會被蓋掉。
def recount_n30(data):
    try:
        anchor = datetime.strptime(data.get('data_through') or data.get('date') or '', '%Y/%m/%d')
    except ValueError:
        anchor = datetime.now()
    since = (anchor - timedelta(days=30)).strftime('%Y/%m/%d')
    upto = anchor.strftime('%Y/%m/%d')
    for s in data['stocks']:
        s['n30'] = sum(1 for t in s['tl'] if since < t['d'] <= upto)

def merge_into_html(attn, disp):
    """合併資料進 HTML"""
    with open(HTML_FILE, 'r', encoding='utf-8') as f:
        html = f.read()
    m = re.search(r'const DATA = (\{.*?\});', html, re.DOTALL)
    if not m:
        print("找不到 DATA"); return
    data = json.loads(m.group(1))

    # 載入產業對照表
    ind_map = {}
    if os.path.exists(IND_FILE):
        with open(IND_FILE, encoding='utf-8') as f:
            ind_map = json.load(f)

    migrated = normalize_tl(data)
    if migrated:
        print(f"  時間軸日期補上年份 {migrated} 筆")

    # 合併注意紀錄
    new_tl = 0
    new_stocks = 0
    added_codes = set()
    attn_latest = ''
    this_year = datetime.now().year
    for rec in attn:
        code_dot = rec['code'] + '.0'
        mmdd = rec['date'][-5:]
        yr = roc_year(rec['date'], this_year)
        has_23 = any(c in rec['clauses'] for c in ['2', '3'])
        has_234 = any(c in rec['clauses'] for c in ['2', '3', '4'])
        full = f"{yr}/{mmdd}"
        attn_latest = max(attn_latest, full)
        tl_entry = {'d': full, 'c': rec['clauses'], 'a': has_23, 'b': has_234}

        stock = next((s for s in data['stocks'] if s['code'] == code_dot), None)
        if stock:
            if not any(t['d'] == full for t in stock['tl']):
                stock['tl'].append(tl_entry)
                stock['tl'].sort(key=lambda x: x['d'])
                stock['n30'] = len(stock['tl'])
                if full >= stock.get('latest', ''):   # 查詢結果不一定照日期排，舊的那筆不能蓋掉最新狀態
                    stock['latest'] = full
                    stock['conds'] = rec['clauses']
                    stock['price'] = rec['price']
                new_tl += 1
        elif code_dot not in added_codes:
            data['stocks'].append({
                'code': code_dot, 'name': rec['name'],
                'ind': ind_map.get(rec['code'], '未分類'),
                'price': rec['price'], 'latest': full,
                'conds': rec['clauses'], 'rA': 0, 'rB': 0, 'rem': 3,
                'tl': [tl_entry], 'n30': 1, 'disp': False
            })
            added_codes.add(code_dot)
            new_stocks += 1

    # 合併處置紀錄
    # 2026-12-23: 櫃買公告的處置期間 period 一起存（以前丟掉，頁面只用「週末以外 5 天」推算，沒扣國定假日/颱風假）。
    # 頁面優先用 period，沒有才推算。已存在但沒有 period 的舊紀錄，這次查到就補上。
    new_period = 0
    for rec in disp:
        code_dot = rec['code'] + '.0'
        d = f"{roc_year(rec['date'], this_year)}/{rec['date'][-5:]}"
        period = norm_period(rec.get('period'))
        old = next((x for x in data['recent_disposals'] if x['code'] == code_dot and x['date'] == d), None)
        if old is None:
            item = {'code': code_dot, 'name': rec['name'], 'date': d, 'reason': rec['reason']}
            if period:
                item['period'] = period
            data['recent_disposals'].append(item)
        elif period and old.get('period') != period:
            old['period'] = period
            new_period += 1
    if new_period:
        print(f"  處置期間補上/更新 {new_period} 筆")

    data['date'] = datetime.now().strftime('%Y/%m/%d')
    data['data_through'] = data_through(html, attn_latest)
    recount_n30(data)
    data['total_stocks'] = len(data['stocks'])

    data_json = json.dumps(data, ensure_ascii=False)
    html = re.sub(r'const DATA = \{.*?\};', f'const DATA = {data_json};', html, count=1, flags=re.DOTALL)
    with open(HTML_FILE, 'w', encoding='utf-8') as f:
        f.write(html)

    print(f"  新增 {new_tl} 筆時間線, {new_stocks} 檔新股票")
    print(f"  總計 {len(data['stocks'])} 檔")

def main():
    today = datetime.now()
    start = today - timedelta(days=30)

    print("啟動 Playwright 瀏覽器...")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()

        print("爬取注意股票...")
        attn = scrape_all(page,
            "https://www.tpex.org.tw/zh-tw/announce/market/esb-attention.html",
            start, today)
        print(f"  共 {len(attn)} 筆注意紀錄")

        print("爬取處置股票...")
        try:
            disp = scrape_disposal(page, start, today)
            print(f"  共 {len(disp)} 筆處置紀錄")
        except Exception as e:
            # 注意股已經抓到了,不要因為處置頁失敗整份丟掉(merge 只新增不刪);在 Actions 頁留黃色警告
            disp = []
            print(f"::warning::處置頁抓取失敗,本次只更新注意股: {type(e).__name__}: {str(e)[:160]}")

        browser.close()

    if attn or disp:
        print("更新 HTML...")
        merge_into_html(attn, disp)
        print(f"\n=== 更新完成 ({today.strftime('%Y/%m/%d')}) ===")
    else:
        print("沒有新資料")

if __name__ == '__main__':
    main()
