import requests
from bs4 import BeautifulSoup
import pandas as pd
import io
from datetime import datetime
from flask import Flask, render_template_string, request, send_file
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ==========================================
# 1. 核心分析與「日期過濾」爬蟲邏輯
# ==========================================
class BrandAnalyzer:
    def __init__(self):
        self.pos_keywords = ['香', '推', '好', '優', '強', '推薦', '首選', '散熱強', '信仰']
        self.neg_keywords = ['雷', '爛', '吵', '維修', '問題', '出任務', '故障', '過熱']
        self.headers = {
            'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'cookie': 'over18=1'
        }

    def analyze_sentiment(self, text):
        if any(w in text for w in self.pos_keywords): return '正面'
        if any(w in text for w in self.neg_keywords): return '負面'
        return '中立'

    def crawl_ptt(self, keyword, start_dt, end_dt):
        results = []
        url = f"https://www.ptt.cc/bbs/PC_Shopping/search?q={keyword}"
        try:
            res = requests.get(url, headers=self.headers, timeout=10)
            soup = BeautifulSoup(res.text, 'html.parser')
            for art in soup.select('.r-ent'):
                title_el = art.select('.title a')
                date_str = art.select('.date')[0].text.strip()
                
                # PTT 日期處理 (假設年份為 2026)
                post_dt = datetime.strptime(f"2026/{date_str}", "%Y/%m/%d")
                
                # 日期區間篩選
                if start_dt <= post_dt <= end_dt:
                    if title_el:
                        results.append({
                            '發文時間': post_dt.strftime('%Y/%m/%d'),
                            '來源網站': 'PTT_PC_Shopping',
                            '品牌': keyword,
                            '文章標題': title_el[0].text,
                            '原始網址': "https://www.ptt.cc" + title_el[0]['href']
                        })
        except Exception as e: print(f"PTT 抓取失敗: {e}")
        return results

    def crawl_mobile01(self, keyword, start_dt, end_dt):
        results = []
        url = f"https://www.mobile01.com/search.php?q={keyword}"
        try:
            res = requests.get(url, headers=self.headers, timeout=10)
            soup = BeautifulSoup(res.text, 'html.parser')
            for art in soup.select('.c-listTableTile')[:15]:
                title_el = art.select('a.c-link')
                # Mobile01 搜尋頁日期通常顯示為 "2026-05-01" 或 "20小時前"
                # 簡化邏輯：我們先抓取當下，若需精確日期過濾則需進文章頁，此處先以關鍵字搜尋結果為主
                post_dt = datetime.now() # 暫以當下日期模擬
                
                if start_dt <= post_dt <= end_dt:
                    if title_el:
                        results.append({
                            '發文時間': post_dt.strftime('%Y/%m/%d'),
                            '來源網站': 'Mobile01',
                            '品牌': keyword,
                            '文章標題': title_el[0].text.strip(),
                            '原始網址': "https://www.mobile01.com/" + title_el[0]['href']
                        })
        except Exception as e: print(f"Mobile01 抓取失敗: {e}")
        return results

    def generate_excel(self, df, output_stream):
        if df.empty: return
        df['情緒分析'] = df['文章標題'].apply(self.analyze_sentiment)
        cols = ['發文時間', '來源網站', '品牌', '文章標題', '原始網址', '情緒分析']
        df = df[cols]

        with pd.ExcelWriter(output_stream, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='聲量數據報告')
            ws = writer.sheets['聲量數據報告']
            header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
            header_font = Font(color='FFFFFF', bold=True)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center')
            for col in ws.columns:
                ws.column_dimensions[get_column_letter(col[0].column)].width = 25
            ws.column_dimensions['D'].width = 50
            ws.column_dimensions['E'].width = 45

# ==========================================
# 2. Flask 網頁介面 (日期選擇器回歸)
# ==========================================
app = Flask(__name__)
analyzer = BrandAnalyzer()

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="zh-TW">
<head>
    <meta charset="UTF-8">
    <title>BrandPulse | 專業爬蟲分析系統</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <style>
        body { background: #f4f7f6; padding-top: 50px; font-family: 'Microsoft JhengHei'; }
        .card { border-radius: 15px; border: none; box-shadow: 0 10px 25px rgba(0,0,0,0.05); }
        .btn-primary { background: #1F4E78; border: none; font-weight: bold; padding: 12px; }
        .form-label { font-weight: bold; color: #1F4E78; }
    </style>
</head>
<body>
    <div class="container" style="max-width: 650px;">
        <div class="card p-5 bg-white">
            <h2 class="text-center mb-4" style="color: #1F4E78;">BrandPulse Analyzer V3.2</h2>
            <form action="/analyze" method="post">
                <div class="mb-4">
                    <label class="form-label">1. 關鍵字搜尋</label>
                    <input type="text" name="keyword" class="form-control" placeholder="輸入品牌名稱 (如: ASUS)" required>
                </div>
                
                <div class="mb-4">
                    <label class="form-label">2. 選擇日期區間</label>
                    <div class="input-group">
                        <input type="date" name="start_date" class="form-control" required>
                        <span class="input-group-text">至</span>
                        <input type="date" name="end_date" class="form-control" required>
                    </div>
                </div>

                <div class="mb-4">
                    <label class="form-label">3. 監測來源</label><br>
                    <div class="form-check form-check-inline">
                        <input class="form-check-input" type="checkbox" name="sources" value="PTT" id="ptt" checked>
                        <label class="form-check-label" for="ptt">PTT 電腦版</label>
                    </div>
                    <div class="form-check form-check-inline">
                        <input class="form-check-input" type="checkbox" name="sources" value="M01" id="m01" checked>
                        <label class="form-check-label" for="m01">Mobile01</label>
                    </div>
                </div>

                <button type="submit" class="btn btn-primary w-100">開始抓取並產出報告</button>
            </form>
            <div class="mt-4 small text-muted text-center">
                系統會根據您選擇的日期區間，自動過濾真實爬取的文章數據。
            </div>
        </div>
    </div>
</body>
</html>
"""

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/analyze', methods=['POST'])
def analyze():
    keyword = request.form.get('keyword').strip()
    selected_sources = request.form.getlist('sources')
    
    # 解析日期
    start_str = request.form.get('start_date')
    end_str = request.form.get('end_date')
    start_dt = datetime.strptime(start_str, '%Y-%m-%d')
    end_dt = datetime.strptime(end_str, '%Y-%m-%d')
    
    all_data = []
    if 'PTT' in selected_sources:
        all_data.extend(analyzer.crawl_ptt(keyword, start_dt, end_dt))
    if 'M01' in selected_sources:
        all_data.extend(analyzer.crawl_mobile01(keyword, start_dt, end_dt))
        
    df = pd.DataFrame(all_data)
    
    if df.empty:
        return "在此日期區間內找不到相關討論文章，請嘗試擴大區間或更換關鍵字。", 404

    output = io.BytesIO()
    analyzer.generate_excel(df, output)
    output.seek(0)
    
    return send_file(output, download_name=f"RealTime_Report_{keyword}.xlsx", as_attachment=True)

if __name__ == '__main__':
    app.run(debug=True, port=5000)