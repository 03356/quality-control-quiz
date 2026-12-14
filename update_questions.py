#!/usr/bin/env python3
"""Refresh both embedded quiz banks from the PCC official XLSX endpoints."""
import datetime as dt
import hashlib
import io
import json
import re
from pathlib import Path
from urllib.parse import urlencode

import openpyxl
import requests

ROOT = Path(__file__).resolve().parent
HTML = ROOT / 'index.html'
API = 'https://pcic.pcc.gov.tw/pwc-web/api/service/qua-qtrain-open-exam/download'
BANKS = {
    '土建': 'question-data',
    '機電': 'electrical-question-data',
}


def download(subject):
    title = f'公共工程品質管理訓練班({subject}) 【115年1月起適用】'
    url = API + '?' + urlencode({'choose': subject, 'qtClassName': title, 'fileType': 'xlsx'})
    response = requests.get(url, timeout=90, headers={'User-Agent': 'Mozilla/5.0'})
    response.raise_for_status()
    if not response.content.startswith(b'PK'):
        raise RuntimeError(f'{subject}：官方回傳不是 XLSX；可能更換版本或阻擋自動下載')
    return response.content, response.url


def parse_xlsx(content, subject):
    workbook = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    sheet = workbook.active
    questions = []
    seen = set()
    header_found = False
    for row in sheet.iter_rows(values_only=True):
        cells = [str(v).strip() if v is not None else '' for v in row[:4]]
        if len(cells) < 4:
            continue
        if cells[0] == '序號' and cells[1] == '課程名稱' and cells[2] == '題目' and cells[3] == '答案':
            header_found = True
            continue
        if not header_found:
            continue
        try:
            number = int(float(cells[0]))
        except (ValueError, TypeError):
            continue
        answer = cells[3].upper().replace('（', '').replace('）', '').replace('(', '').replace(')', '').strip()
        if answer not in ('A', 'B', 'C', 'D') or not cells[1] or not cells[2] or number in seen:
            raise RuntimeError(f'{subject}：第 {number} 題資料不完整、答案錯誤或題號重複，停止更新')
        seen.add(number)
        questions.append({'id': number, 'unit': cells[1], 'text': cells[2], 'answer': answer})
    if len(questions) < 100:
        raise RuntimeError(f'{subject}：只解析到 {len(questions)} 題，停止更新以保護原題庫')
    return questions


def update_html(html, script_id, subject, questions, source):
    pattern = re.compile(r'(<script\b(?=[^>]*\bid=["\']' + re.escape(script_id) + r'["\'])[^>]*>)(.*?)(</script\s*>)', re.S | re.I)
    match = pattern.search(html)
    if not match:
        raise RuntimeError(f'index.html 缺少 {script_id} 題庫資料區塊')
    old = json.loads(match.group(2))
    if old.get('questions') == questions:
        print(f'{subject}：{len(questions)} 題，沒有變更')
        return html, False
    digest = hashlib.sha256(json.dumps(questions, ensure_ascii=False, sort_keys=True).encode('utf-8')).hexdigest()[:12]
    data = {
        'version': f'{subject}題庫 {digest}',
        'updated': dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).strftime('%Y-%m-%d %H:%M（臺灣時間）'),
        'source': source,
        'questions': questions,
    }
    payload = json.dumps(data, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c')
    return html[:match.start(2)] + payload + html[match.end(2):], True


def main():
    original = HTML.read_text(encoding='utf-8')
    html = original
    # Download and validate BOTH banks before writing anything.
    downloads = {subject: download(subject) for subject in BANKS}
    parsed = {subject: parse_xlsx(downloads[subject][0], subject) for subject in BANKS}
    for subject, script_id in BANKS.items():
        html, _ = update_html(html, script_id, subject, parsed[subject], downloads[subject][1])
    if html != original:
        HTML.write_text(html, encoding='utf-8')
        print('土建及機電題庫檢查完成，index.html 已更新')
    else:
        print('兩份題庫都沒有變更')


if __name__ == '__main__':
    main()
