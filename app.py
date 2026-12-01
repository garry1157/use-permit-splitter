#!/usr/bin/env python3
"""
准用證 PDF 處理網站
- 上傳掃描 PDF，每 2 頁分割成一份准用證
- 命名：年份 大廈名稱L機號.pdf （例：2026 重慶大廈L1.pdf）
- 更新累積 Excel（Master list）
- 提供 ZIP 下載（所有分割 PDF + 更新後的 Excel）
"""

import os
import re
import io
import zipfile
import tempfile
import json
import uuid
from datetime import datetime, date
from pathlib import Path
from threading import Thread, Lock

from flask import Flask, request, send_file, render_template_string, flash, redirect, url_for, jsonify
from werkzeug.utils import secure_filename
from pypdf import PdfReader, PdfWriter
from pdf2image import convert_from_path
import pytesseract
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# ============================================================
# 設定
# ============================================================
BASE_DIR = Path(__file__).parent
DATA_DIR = BASE_DIR / "data"
TESSDATA_DIR = BASE_DIR / "tessdata"
UPLOAD_DIR = BASE_DIR / "uploads"
JOBS_DIR = BASE_DIR / "jobs"
DATA_DIR.mkdir(exist_ok=True)
UPLOAD_DIR.mkdir(exist_ok=True)
JOBS_DIR.mkdir(exist_ok=True)

EXCEL_PATH = DATA_DIR / "master.xlsx"

# 工作狀態儲存（記憶體 + 檔案）
jobs = {}
jobs_lock = Lock()

import urllib.request
import threading
import time
import gc
import sys

def log(msg):
    """強制輸出到 stdout（Render Logs 可見）"""
    print(msg, flush=True)

_tessdata_ready = False
_tessdata_error = None

def ensure_tessdata():
    """背景下載 OCR 語言資料（eng + chi_tra）"""
    global _tessdata_ready, _tessdata_error
    TESSDATA_DIR.mkdir(parents=True, exist_ok=True)
    os.environ["TESSDATA_PREFIX"] = str(TESSDATA_DIR)

    files = {
        "eng.traineddata": "https://github.com/tesseract-ocr/tessdata/raw/main/eng.traineddata",
        "chi_tra.traineddata": "https://github.com/tesseract-ocr/tessdata/raw/main/chi_tra.traineddata",
    }
    for name, url in files.items():
        dest = TESSDATA_DIR / name
        if dest.exists():
            continue
        log(f"正在下載 {name}...")
        try:
            urllib.request.urlretrieve(url, dest)
            log(f"{name} 下載完成")
        except Exception as e:
            log(f"下載 {name} 失敗：{e}")
            _tessdata_error = str(e)

    if (TESSDATA_DIR / "eng.traineddata").exists():
        _tessdata_ready = True
        log("tessdata 就緒")
    else:
        log("eng.traineddata 缺失，OCR 將失敗")

# 背景啟動下載，讓服務先可回應
threading.Thread(target=ensure_tessdata, daemon=True).start()

app = Flask(__name__)
app.secret_key = "permit-split-key-2026"
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 200MB

# 健康檢查（Render 需要）
@app.route("/health")
def health():
    status = "ready" if _tessdata_ready else "downloading"
    return {"status": status, "tessdata_ready": _tessdata_ready}, 200

# ============================================================
# HTML 模板
# ============================================================
HTML = """
<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8">
  <title>准用證分割與 Excel 更新</title>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Noto Sans TC", sans-serif;
           background: #f4f6f8; margin: 0; padding: 20px; color: #222; }
    .container { max-width: 860px; margin: 0 auto; background: white; padding: 28px;
                 border-radius: 12px; box-shadow: 0 2px 12px rgba(0,0,0,.08); }
    h1 { margin-top: 0; color: #1a3c6e; }
    .upload-box { border: 2px dashed #c8ccd4; border-radius: 10px; padding: 40px; text-align: center;
                  background: #fafbfc; margin: 20px 0; }
    .upload-box:hover { border-color: #4a90d9; }
    input[type=file] { margin: 12px 0; }
    button, .btn { background: #1a73e8; color: white; border: none; padding: 12px 24px;
                   border-radius: 6px; font-size: 16px; cursor: pointer; text-decoration: none; display: inline-block; }
    button:hover, .btn:hover { background: #1557b0; }
    .btn-secondary { background: #5f6368; }
    .btn-secondary:hover { background: #3c4043; }
    .flash { padding: 12px 16px; border-radius: 6px; margin: 12px 0; }
    .flash.success { background: #e6f4ea; color: #137333; }
    .flash.error { background: #fce8e6; color: #c5221f; }
    .info { background: #e8f0fe; padding: 14px; border-radius: 8px; margin: 16px 0; font-size: 14px; }
    table { width: 100%; border-collapse: collapse; margin-top: 16px; font-size: 14px; }
    th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
    th { background: #f1f3f4; }
    .actions { margin-top: 20px; display: flex; gap: 12px; flex-wrap: wrap; }
  </style>
</head>
<body>
  <div class="container">
    <h1>准用證 PDF 分割與 Excel 累積更新</h1>

    {% with messages = get_flashed_messages(with_categories=true) %}
      {% if messages %}
        {% for cat, msg in messages %}
          <div class="flash {{ cat }}">{{ msg }}</div>
        {% endfor %}
      {% endif %}
    {% endwith %}

    <div id="excel-status" class="info" style="background:#fff3cd;">
      檢查 Excel 狀態中…
    </div>
    <script>
    async function checkExcel() {
      try {
        const r = await fetch('/excel-status');
        const d = await r.json();
        const el = document.getElementById('excel-status');
        if (d.exists) {
          el.style.background = '#e6f4ea';
          el.innerHTML = '✅ Excel 已就緒（' + d.filename + '）';
        } else {
          el.style.background = '#fce8e6';
          el.innerHTML = '⚠️ 尚未上傳 Excel。請先上傳初始 Excel，否則無法處理 PDF。';
        }
      } catch (e) {}
    }
    checkExcel();
    </script>

    <div class="info">
      <strong>功能說明：</strong><br>
      1. 上傳掃描的准用證 PDF（每份准用證 2 頁）<br>
      2. 自動分割、命名（例：<code>2026 重慶大廈L1.pdf</code>）<br>
      3. 大檔會<strong>自動分批</strong>處理（每批約 10 頁），避免記憶體不足<br>
      4. 用 Location ID 更新 Excel 的 O、P、S 欄（S = 今日上傳日期）<br>
      5. 找不到的 Location ID 會在最底新增一列（只填 I、J、N、O、P、S）<br>
      6. Excel 會一直累積保存，不會每次重置<br>
      7. 下載 ZIP（所有分割 PDF + 更新後的 Excel）
    </div>

    <script>
    async function checkStatus() {
      try {
        const r = await fetch('/health');
        const d = await r.json();
        const el = document.getElementById('ocr-status');
        if (!d.tessdata_ready) {
          el.style.display = 'block';
          el.innerHTML = '⏳ 中文 OCR 資料正在下載中（約 56MB），完成後即可處理 PDF…';
          setTimeout(checkStatus, 3000);
        } else {
          el.style.display = 'block';
          el.style.background = '#e6f4ea';
          el.innerHTML = '✅ OCR 已就緒，可以開始上傳 PDF';
        }
      } catch (e) {}
    }
    checkStatus();
    </script>

    <h3>上傳 / 更換初始 Excel</h3>
    <form method="post" action="/upload-excel" enctype="multipart/form-data" style="margin-bottom: 24px;">
      <input type="file" name="excel" accept=".xlsx" required>
      <button type="submit">上傳 Excel（會覆蓋目前累積檔）</button>
      <p style="font-size:13px;color:#666;margin-top:6px;">第一次使用或想重置時上傳。之後所有更新都會累積在這份檔案上。</p>
    </form>

    <h3>處理准用證 PDF</h3>
    <form method="post" enctype="multipart/form-data" id="pdf-form">
      <div class="upload-box">
        <p><strong>選擇 PDF 檔案</strong>（可一次選多個）</p>
        <input type="file" name="pdfs" accept=".pdf" multiple required>
        <br>
        <button type="submit" id="submit-btn">開始處理</button>
      </div>
    </form>

    <div id="progress-box" style="display:none; margin:20px 0;">
      <div style="background:#e8f0fe; padding:16px; border-radius:8px;">
        <div id="progress-text">準備中…</div>
        <div style="background:#ddd; border-radius:6px; height:20px; margin-top:10px; overflow:hidden;">
          <div id="progress-bar" style="background:#1a73e8; height:100%; width:0%; transition:width 0.3s;"></div>
        </div>
        <div id="progress-detail" style="font-size:13px; color:#555; margin-top:8px;"></div>
      </div>
    </div>

    <div id="result-box" style="display:none;">
      <h2>本次處理結果</h2>
      <div id="result-table"></div>
      <div class="actions">
        <a class="btn" id="download-link" href="#">下載本次 ZIP（PDF + Excel）</a>
      </div>
    </div>

    <script>
    const form = document.getElementById('pdf-form');
    const progressBox = document.getElementById('progress-box');
    const progressText = document.getElementById('progress-text');
    const progressBar = document.getElementById('progress-bar');
    const progressDetail = document.getElementById('progress-detail');
    const resultBox = document.getElementById('result-box');
    const resultTable = document.getElementById('result-table');
    const downloadLink = document.getElementById('download-link');
    const submitBtn = document.getElementById('submit-btn');

    form.addEventListener('submit', async (e) => {
      e.preventDefault();
      submitBtn.disabled = true;
      submitBtn.textContent = '上傳中…';
      progressBox.style.display = 'block';
      resultBox.style.display = 'none';
      progressText.textContent = '正在上傳檔案…';
      progressBar.style.width = '5%';

      const formData = new FormData(form);
      try {
        const res = await fetch('/start', { method: 'POST', body: formData });
        const data = await res.json();
        if (!data.job_id) throw new Error(data.error || '啟動失敗');
        pollStatus(data.job_id);
      } catch (err) {
        progressText.textContent = '錯誤：' + err.message;
        submitBtn.disabled = false;
        submitBtn.textContent = '開始處理';
      }
    });

    async function pollStatus(jobId) {
      try {
        const res = await fetch('/status/' + jobId);
        const data = await res.json();
        progressText.textContent = data.message || '處理中…';
        progressBar.style.width = (data.progress || 0) + '%';
        progressDetail.textContent = data.detail || '';

        if (data.status === 'done') {
          showResults(data.results, jobId);
          submitBtn.disabled = false;
          submitBtn.textContent = '開始處理';
        } else if (data.status === 'error') {
          progressText.textContent = '處理失敗：' + (data.error || '未知錯誤');
          submitBtn.disabled = false;
          submitBtn.textContent = '開始處理';
        } else {
          setTimeout(() => pollStatus(jobId), 1500);
        }
      } catch (err) {
        progressText.textContent = '查詢狀態失敗，稍後重試…';
        setTimeout(() => pollStatus(jobId), 3000);
      }
    }

    function showResults(results, jobId) {
      progressBox.style.display = 'none';
      resultBox.style.display = 'block';
      downloadLink.href = '/download-zip/' + jobId;

      let html = '<table><tr><th>檔名</th><th>Location ID</th><th>大廈</th><th>機號</th><th>到期日</th><th>5年檢</th><th>狀態</th></tr>';
      (results || []).forEach(r => {
        html += `<tr>
          <td>${r.filename || '-'}</td>
          <td>${r.location_id || '-'}</td>
          <td>${r.building || '-'}</td>
          <td>${r.lift_no || '-'}</td>
          <td>${r.expiry || '-'}</td>
          <td>${r.five_year || '-'}</td>
          <td>${r.status || '-'}</td>
        </tr>`;
      });
      html += '</table>';
      resultTable.innerHTML = html;
    }
    </script>

    <div class="actions">
      <a class="btn btn-secondary" href="/download-excel">下載目前累積的 Excel</a>
    </div>
  </div>
</body>
</html>
"""

# ============================================================
# 工具函式
# ============================================================
def normalize_location_id(loc_id: str) -> str:
    if not loc_id:
        return ""
    s = str(loc_id).strip()
    s = s.replace(" ", "").replace("　", "")
    s = s.replace("－", "-").replace("﹣", "-").replace("–", "-").replace("—", "-")
    return s.upper()


def extract_building_name(text: str) -> str:
    """從地址文字中抽出大廈名稱（優先中文，處理 OCR 空格）"""
    # 把中文字之間的空格去掉
    cleaned = re.sub(r"([\u4e00-\u9fff])\s+([\u4e00-\u9fff])", r"\1\2", text)
    cleaned = re.sub(r"([\u4e00-\u9fff])\s+([\u4e00-\u9fff])", r"\1\2", cleaned)

    # 優先在「地址」後面找
    addr_m = re.search(r"地址(.{0,80})", cleaned)
    search_text = addr_m.group(1) if addr_m else cleaned

    pattern = r"([\u4e00-\u9fff]{2,15}(?:大廈|樓|中心|邨|苑|閣|公寓|花園|廣場|酒店|書院|小學|中學|醫院|署|所))"
    matches = re.findall(pattern, search_text)
    if matches:
        # 排除「機電工程署」這類抬頭，並清理開頭的「號」
        filtered = []
        for m in matches:
            if "工程署" in m or "機電" in m:
                continue
            # 去掉開頭的「號」或數字
            m = re.sub(r"^[0-9號至]+", "", m)
            if len(m) >= 2:
                filtered.append(m)
        if filtered:
            return max(filtered, key=len)
        return max(matches, key=len)

    # fallback 英文
    eng = re.search(r"([A-Z][A-Z\s]+(?:MANSIONS|BUILDING|CENTRE|CENTER|PLAZA|TOWER|HOUSE))", text, re.I)
    if eng:
        return eng.group(1).title().replace("  ", " ")
    return ""


def parse_date_from_text(text: str) -> str | None:
    """從 OCR 文字抽出日期，回傳 YYYY-MM-DD"""
    t = re.sub(r"\s+", " ", text)
    patterns = [
        r"(\d{1,2})\s*[/\-]\s*(\d{1,2})\s*[/\-]\s*(\d{4})",
        r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?",
        r"(\d{1,2})\s+([A-Za-z]+)\s*,?\s*(\d{4})",
    ]
    for pat in patterns:
        for m in re.finditer(pat, t, re.I):
            g = m.groups()
            try:
                if "年" in pat:
                    y, mo, d = int(g[0]), int(g[1]), int(g[2])
                elif g[1].isalpha():
                    months = {"january":1,"february":2,"march":3,"april":4,"may":5,"june":6,
                              "july":7,"august":8,"september":9,"october":10,"november":11,"december":12,
                              "dec":12,"jan":1,"feb":2,"mar":3,"apr":4,"jun":6,"jul":7,"aug":8,"sep":9,"oct":10,"nov":11}
                    d, mo, y = int(g[0]), months.get(g[1].lower()[:3], 0), int(g[2])
                    if mo == 0:
                        continue
                else:
                    d, mo, y = int(g[0]), int(g[1]), int(g[2])
                if 2000 <= y <= 2100 and 1 <= mo <= 12 and 1 <= d <= 31:
                    return f"{y:04d}-{mo:02d}-{d:02d}"
            except Exception:
                continue
    return None


import time
import gc

def ocr_pages(pdf_path: str, page_indices: list[int]) -> list[str]:
    """對指定頁面做 OCR（低記憶體 + 計時）"""
    texts = []
    for idx in page_indices:
        page_num = idx + 1
        t0 = time.time()

        # 低 DPI + 單頁
        images = convert_from_path(
            pdf_path,
            first_page=page_num,
            last_page=page_num,
            dpi=100,          # 再降低
            thread_count=1,
            grayscale=True,
        )
        t_convert = time.time() - t0

        if not images:
            texts.append("")
            continue

        img = images[0]
        w, h = img.size
        # 更積極縮小
        if w > 900:
            img = img.resize((900, int(h * 900 / w)))
        t_resize = time.time() - t0

        # 只用英文模型（快 3–5 倍）
        text = pytesseract.image_to_string(
            img,
            lang="eng",
            config="--psm 6 --oem 1",
        )
        t_ocr = time.time() - t0

        print(f"[OCR] page {page_num}: convert={t_convert:.1f}s resize={t_resize-t_convert:.1f}s ocr={t_ocr-t_resize:.1f}s total={t_ocr:.1f}s size={img.size}")

        texts.append(text)
        del img, images
        gc.collect()
    return texts


def get_building_lookup() -> dict:
    """從 Excel 建立 Location ID → 大廈名稱 對照"""
    lookup = {}
    if not EXCEL_PATH.exists():
        return lookup
    try:
        wb = load_workbook(EXCEL_PATH, read_only=True, data_only=True)
        ws = wb["Master list"]
        for row in range(3, ws.max_row + 1):
            loc = ws.cell(row, 14).value  # N
            building = ws.cell(row, 9).value  # I
            if loc and building:
                norm = normalize_location_id(str(loc))
                if norm:
                    lookup[norm] = str(building).strip()
        wb.close()
    except Exception as e:
        print(f"讀取大廈對照失敗: {e}")
    return lookup


def extract_english_building(text: str) -> str:
    """從英文 OCR 文字抽出大廈名稱"""
    # 常見模式：CHUNG KING MANSIONS, ...
    m = re.search(
        r"([A-Z][A-Z0-9\s\-]{3,40}(?:MANSIONS|BUILDING|CENTRE|CENTER|PLAZA|TOWER|HOUSE|COURT|GARDEN|ESTATE))",
        text,
        re.I,
    )
    if m:
        name = re.sub(r"\s+", " ", m.group(1)).strip().title()
        return name
    return ""


def extract_permit_info(front_text: str, back_text: str, building_lookup: dict = None) -> dict:
    """從正反面 OCR 文字抽出資料（英文模型，寬鬆匹配）"""
    info = {
        "location_id": "",
        "lift_no": "",
        "building": "",
        "issue_year": "",
        "expiry": "",
        "five_year": "",
    }

    # 把多個空白合併，方便匹配
    front = re.sub(r"\s+", " ", front_text)
    back = re.sub(r"\s+", " ", back_text)

    # Location ID（允許中間有空格或奇怪字元）
    loc_m = re.search(r"(\d{6,7})\s*[-–—_ ]\s*(\d{3})", front)
    if loc_m:
        info["location_id"] = f"{loc_m.group(1)}-{loc_m.group(2)}"

    # Lift No（多種寫法）
    lift_patterns = [
        r"Lift\s*No\.?\s*[:\.]?\s*([A-Z]?\d{1,3})",
        r"No\.?\s*[:\.]?\s*([A-Z]?\d{1,3})",
        r"Lift\s*([A-Z]?\d{1,3})",
    ]
    for pat in lift_patterns:
        m = re.search(pat, front, re.I)
        if m:
            info["lift_no"] = m.group(1).strip()
            break

    # 大廈名稱：優先從 Excel 查
    if building_lookup and info["location_id"]:
        norm = normalize_location_id(info["location_id"])
        if norm in building_lookup:
            info["building"] = building_lookup[norm]

    # 找不到才用英文名
    if not info["building"]:
        info["building"] = extract_english_building(front)

    # 日期（允許 / - . 或空格）
    date_matches = list(re.finditer(
        r"(\d{1,2})\s*[/\-\.]\s*(\d{1,2})\s*[/\-\.]\s*(\d{4})",
        front
    ))
    dates = []
    for m in date_matches:
        try:
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if 2000 <= y <= 2100 and 1 <= mo <= 12 and 1 <= d <= 31:
                dates.append(f"{y:04d}-{mo:02d}-{d:02d}")
        except Exception:
            pass

    if len(dates) >= 2:
        info["expiry"] = dates[0]
        info["issue_year"] = dates[1][:4]
    elif len(dates) == 1:
        info["expiry"] = dates[0]
        info["issue_year"] = dates[0][:4]

    # 5年檢（背面）
    five = parse_date_from_text(back)
    if five:
        info["five_year"] = five

    # Debug：印出抽到的結果
    print(f"[EXTRACT] loc={info['location_id']} lift={info['lift_no']} building={info['building'][:30] if info['building'] else ''} expiry={info['expiry']}")

    return info


def update_excel(permits: list[dict], upload_date: date) -> list[dict]:
    """更新累積的 Excel，回傳每筆的狀態"""
    if not EXCEL_PATH.exists():
        raise FileNotFoundError("找不到 master.xlsx，請先放置初始 Excel 到 data/ 資料夾")

    wb = load_workbook(EXCEL_PATH)
    ws = wb["Master list"]

    # 建立 Location ID 對應列號（從第 3 列開始）
    loc_to_row = {}
    for row in range(3, ws.max_row + 1):
        cell_val = ws.cell(row, 14).value  # Column N
        if cell_val:
            norm = normalize_location_id(str(cell_val))
            if norm:
                loc_to_row[norm] = row

    results = []
    next_new_row = ws.max_row + 1

    for p in permits:
        norm_id = normalize_location_id(p["location_id"])
        status = ""
        if norm_id and norm_id in loc_to_row:
            row = loc_to_row[norm_id]
            # 更新 O, P, S
            if p["expiry"]:
                ws.cell(row, 15).value = p["expiry"]  # O
            if p["five_year"]:
                ws.cell(row, 16).value = p["five_year"]  # P
            ws.cell(row, 19).value = upload_date.strftime("%Y-%m-%d")  # S
            status = "已更新"
        else:
            # 新增一列
            row = next_new_row
            next_new_row += 1
            # 只填 I, J, N, O, P, S
            ws.cell(row, 9).value = p["building"] or ""          # I 大廈
            ws.cell(row, 10).value = p["lift_no"] or ""          # J 機號
            ws.cell(row, 14).value = p["location_id"] or ""      # N Location ID
            if p["expiry"]:
                ws.cell(row, 15).value = p["expiry"]             # O
            if p["five_year"]:
                ws.cell(row, 16).value = p["five_year"]          # P
            ws.cell(row, 19).value = upload_date.strftime("%Y-%m-%d")  # S
            status = "新增列"
            if norm_id:
                loc_to_row[norm_id] = row

        p["status"] = status
        results.append(p)

    wb.save(EXCEL_PATH)
    return results


def process_pdf(pdf_path: str, original_name: str, progress_cb=None, building_lookup=None) -> tuple[list[dict], list[tuple[str, bytes]]]:
    """處理一個 PDF（低記憶體）"""
    reader = PdfReader(pdf_path)
    total_pages = len(reader.pages)
    permits = []
    pdf_files = []

    if building_lookup is None:
        building_lookup = get_building_lookup()

    num_permits = total_pages // 2
    for n, i in enumerate(range(0, total_pages - 1, 2)):
        if progress_cb:
            progress_cb(n, num_permits)

        # 分割 PDF
        writer = PdfWriter()
        writer.add_page(reader.pages[i])
        writer.add_page(reader.pages[i + 1])

        # OCR（英文模型）
        texts = ocr_pages(pdf_path, [i, i + 1])
        log(f"[OCR RAW front] {texts[0][:300].replace(chr(10), ' ')}")
        info = extract_permit_info(texts[0], texts[1], building_lookup)

        # 命名
        year = info["issue_year"] or "XXXX"
        building = info["building"] or "未知大廈"
        lift = info["lift_no"] or "?"
        safe_building = re.sub(r'[\\/:*?"<>|]', "", building)
        filename = f"{year} {safe_building}L{lift}.pdf"

        base = filename
        counter = 1
        while any(f[0] == filename for f in pdf_files):
            filename = f"{year} {safe_building}L{lift}_{counter}.pdf"
            counter += 1

        buf = io.BytesIO()
        writer.write(buf)
        pdf_files.append((filename, buf.getvalue()))
        buf.close()

        info["filename"] = filename
        permits.append(info)

        # 即使資料不完整也保留（方便 debug）
        if not info.get("location_id") and not info.get("lift_no"):
            print(f"[WARN] 資料不完整，仍產出檔案: {filename}")

        # 釋放
        del writer, texts, info
        gc.collect()

    return permits, pdf_files


# ============================================================
# 背景工作
# ============================================================
def save_job(job_id, data):
    with jobs_lock:
        jobs[job_id] = data
        job_file = JOBS_DIR / f"{job_id}.json"
        # 不存 results 裡太大的東西，只存狀態
        serializable = {k: v for k, v in data.items() if k != "pdfs_data"}
        job_file.write_text(json.dumps(serializable, ensure_ascii=False, default=str), encoding="utf-8")


def load_job(job_id):
    with jobs_lock:
        if job_id in jobs:
            return jobs[job_id]
    job_file = JOBS_DIR / f"{job_id}.json"
    if job_file.exists():
        return json.loads(job_file.read_text(encoding="utf-8"))
    return None


def split_pdf_into_batches(pdf_path: str, pages_per_batch: int = 10) -> list[str]:
    """把大 PDF 拆成多個小批次檔案（每批約 10 頁），回傳臨時檔路徑列表"""
    reader = PdfReader(pdf_path)
    total = len(reader.pages)
    if total <= pages_per_batch:
        return [pdf_path]

    batch_paths = []
    for start in range(0, total, pages_per_batch):
        end = min(start + pages_per_batch, total)
        # 確保偶數頁（每份准用證 2 頁）
        if (end - start) % 2 == 1 and end < total:
            end -= 1
        if end <= start:
            continue
        writer = PdfWriter()
        for p in range(start, end):
            writer.add_page(reader.pages[p])
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
        writer.write(tmp)
        tmp.close()
        batch_paths.append(tmp.name)
        del writer
    return batch_paths


def process_job(job_id, saved_files):
    """背景處理工作（自動分批）"""
    try:
        log(f"[JOB] 開始處理 job={job_id} files={len(saved_files)}")
        save_job(job_id, {"status": "running", "progress": 2, "message": "分析檔案並分批…", "detail": ""})

        # 先把所有大檔拆成小批次
        all_batches = []  # [(display_name, path), ...]
        for orig_name, tmp_path in saved_files:
            batches = split_pdf_into_batches(tmp_path, pages_per_batch=10)
            for i, bp in enumerate(batches):
                label = f"{orig_name} (批次 {i+1}/{len(batches)})" if len(batches) > 1 else orig_name
                all_batches.append((label, bp))
            # 如果拆過，原始檔可以刪
            if len(batches) > 1 and batches[0] != tmp_path:
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass

        total_batches = len(all_batches)
        all_permits = []
        all_pdfs = []
        upload_date = date.today()
        building_lookup = get_building_lookup()  # 一次載入

        for idx, (label, batch_path) in enumerate(all_batches):
            base_pct = 5 + int(75 * idx / max(total_batches, 1))
            save_job(job_id, {
                "status": "running",
                "progress": base_pct,
                "message": f"正在處理批次 {idx+1}/{total_batches}",
                "detail": label
            })

            try:
                def progress_cb(current, total, _idx=idx, _label=label):
                    pct = 5 + int(75 * (_idx + current / max(total, 1)) / max(total_batches, 1))
                    save_job(job_id, {
                        "status": "running",
                        "progress": min(pct, 82),
                        "message": f"批次 { _idx+1}/{total_batches}：第 {current+1}/{total} 份",
                        "detail": _label
                    })

                permits, pdfs = process_pdf(batch_path, label, progress_cb, building_lookup)
                all_permits.extend(permits)
                all_pdfs.extend(pdfs)
            except Exception as e:
                print(f"處理 {label} 失敗: {e}")
            finally:
                # 刪除批次臨時檔
                try:
                    if batch_path not in [p for _, p in saved_files]:
                        os.unlink(batch_path)
                except Exception:
                    pass
                gc.collect()

        if not all_permits:
            save_job(job_id, {
                "status": "error",
                "progress": 100,
                "error": "未能識別出准用證。"
            })
            return

        # Excel 更新（有就更新，沒有就跳過）
        excel_updated = False
        if EXCEL_PATH.exists():
            save_job(job_id, {"status": "running", "progress": 88, "message": "正在更新 Excel…", "detail": ""})
            try:
                updated = update_excel(all_permits, upload_date)
                excel_updated = True
            except Exception as e:
                log(f"[EXCEL] 更新失敗，跳過: {e}")
                updated = all_permits
        else:
            log("[EXCEL] 沒有 master.xlsx，跳過更新")
            updated = all_permits
            for p in updated:
                p["status"] = "僅分割（無 Excel）"

        # 儲存結果
        session_dir = UPLOAD_DIR / job_id
        session_dir.mkdir(exist_ok=True)
        log(f"[SAVE] 準備寫入 {len(all_pdfs)} 個 PDF 到 {session_dir}")
        written = 0
        for name, data in all_pdfs:
            if not data:
                log(f"[SAVE] 跳過空檔案: {name}")
                continue
            # 清理檔名
            safe_name = re.sub(r'[\\/:*?"<>|]', "_", name)
            (session_dir / safe_name).write_bytes(data)
            written += 1
        log(f"[SAVE] 已寫入 {written} 個檔案")

        # 有 Excel 才複製進 ZIP
        if excel_updated and EXCEL_PATH.exists():
            import shutil
            shutil.copy(EXCEL_PATH, session_dir / "准用證到期日及預檢表提交日期_已更新.xlsx")
            log("[SAVE] 已複製 Excel")

        msg = f"完成！共處理 {len(updated)} 份准用證"
        if excel_updated:
            msg += f"（已更新 Excel，分 {total_batches} 批）"
        else:
            msg += f"（僅分割 PDF，無 Excel，分 {total_batches} 批）"

        save_job(job_id, {
            "status": "done",
            "progress": 100,
            "message": msg,
            "results": updated,
            "session_id": job_id
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        save_job(job_id, {"status": "error", "progress": 100, "error": str(e)})


# ============================================================
# 路由
# ============================================================
@app.route("/")
def index():
    return render_template_string(HTML)


@app.route("/start", methods=["POST"])
def start_job():
    files = request.files.getlist("pdfs")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "請選擇至少一個 PDF 檔案"}), 400

    job_id = datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6]
    saved_files = []

    for f in files:
        if not f.filename or not f.filename.lower().endswith(".pdf"):
            continue
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
        f.save(tmp.name)
        tmp.close()
        saved_files.append((f.filename, tmp.name))

    if not saved_files:
        return jsonify({"error": "沒有有效的 PDF 檔案"}), 400

    save_job(job_id, {"status": "queued", "progress": 0, "message": "已收到，準備處理…"})

    thread = Thread(target=process_job, args=(job_id, saved_files), daemon=True)
    thread.start()

    return jsonify({"job_id": job_id})


@app.route("/status/<job_id>")
def job_status(job_id):
    data = load_job(job_id)
    if not data:
        return jsonify({"status": "error", "error": "找不到此工作"}), 404
    return jsonify(data)


@app.route("/download-zip/<job_id>")
def download_zip(job_id):
    session_dir = UPLOAD_DIR / job_id
    if not session_dir.exists():
        log(f"[DOWNLOAD] 目錄不存在: {session_dir}")
        flash("結果已過期或不存在", "error")
        return redirect(url_for("index"))

    files = list(session_dir.iterdir())
    log(f"[DOWNLOAD] job={job_id} 找到 {len(files)} 個檔案")
    if not files:
        flash("ZIP 內沒有檔案", "error")
        return redirect(url_for("index"))

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in files:
            if p.is_file():
                zf.write(p, p.name)
                log(f"[DOWNLOAD] 加入 {p.name} ({p.stat().st_size} bytes)")
    zip_buf.seek(0)

    return send_file(
        zip_buf,
        as_attachment=True,
        download_name=f"准用證分割_{job_id}.zip",
        mimetype="application/zip",
    )


@app.route("/excel-status")
def excel_status():
    exists = EXCEL_PATH.exists()
    return jsonify({
        "exists": exists,
        "filename": "master.xlsx" if exists else None,
        "path": str(EXCEL_PATH)
    })


@app.route("/upload-excel", methods=["POST"])
def upload_excel():
    f = request.files.get("excel")
    if not f or not f.filename.lower().endswith(".xlsx"):
        flash("請選擇 .xlsx 檔案", "error")
        return redirect(url_for("index"))
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        f.save(EXCEL_PATH)
        log(f"[EXCEL] 已上傳並儲存到 {EXCEL_PATH}")
        flash("Excel 已上傳並設為目前累積檔案", "success")
    except Exception as e:
        log(f"[EXCEL] 上傳失敗: {e}")
        flash(f"上傳失敗：{str(e)}", "error")
    return redirect(url_for("index"))


@app.route("/download-excel")
def download_excel():
    if not EXCEL_PATH.exists():
        flash("尚未有 Excel 檔案", "error")
        return redirect(url_for("index"))
    return send_file(
        EXCEL_PATH,
        as_attachment=True,
        download_name="准用證到期日及預檢表提交日期_累積.xlsx",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    print(f"Excel 路徑: {EXCEL_PATH}")
    print(f"Tesseract 語言資料: {TESSDATA_DIR}")
    print(f"Listening on port {port}")
    app.run(host="0.0.0.0", port=port, debug=False)
