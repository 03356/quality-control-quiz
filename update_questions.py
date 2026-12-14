#!/usr/bin/env python3
"""Download latest civil-engineering quality-management XLSX and rebuild embedded quiz data."""
import argparse
import datetime as dt
import hashlib
import io
import json
import os
from pathlib import Path
import re
from urllib.parse import urljoin, urlparse
import requests
from bs4 import BeautifulSoup
import openpyxl

ROOT=Path(__file__).resolve().parent
START='<script id="question-data" type="application/json">'
END='</script>'

def get_xlsx(url):
    r=requests.get(url,timeout=45,headers={'User-Agent':'Mozilla/5.0 (compatible; QuestionBankUpdater/1.0)'})
    r.raise_for_status()
    if r.content[:2]==b'PK':return r.content,r.url
    soup=BeautifulSoup(r.content,'html.parser')
    choices=[]
    for a in soup.select('a[href]'):
        href=urljoin(r.url,a.get('href'))
        if urlparse(href).path.lower().endswith(('.xlsx','.xlsm')):
            label=(a.get_text(' ',strip=True)+' '+href).lower()
            score=sum(word in label for word in ['土建','品管','品質管理','題庫','測驗'])
            choices.append((score,href))
    if not choices:raise RuntimeError('來源網頁沒有找到可下載的 .xlsx/.xlsm 連結；請提供 Excel 直接下載網址。')
    choices.sort(key=lambda x:x[0],reverse=True)
    file_url=choices[0][1]
    r=requests.get(file_url,timeout=60,headers={'User-Agent':'Mozilla/5.0 (compatible; QuestionBankUpdater/1.0)'})
    r.raise_for_status()
    if r.content[:2]!=b'PK':raise RuntimeError('下載內容不是有效的 Excel 檔案，可能需要登入或網頁有防爬限制。')
    return r.content,r.url

def parse_xlsx(content):
    book=openpyxl.load_workbook(io.BytesIO(content),read_only=True,data_only=True)
    sheet=book.active
    questions=[];header=None
    for row in sheet.iter_rows(values_only=True):
        cells=[str(v).strip() if v is not None else '' for v in row[:4]]
        if len(cells)<4:continue
        if cells[:4]==['序號','課程名稱','題目','答案']:
            header=True;continue
        if not header:continue
        try:ident=int(float(cells[0]))
        except (ValueError,TypeError):continue
        answer=cells[3].upper().replace('（','').replace('）','').strip()
        if answer not in ('A','B','C','D') or not cells[2]:continue
        questions.append({'id':ident,'unit':cells[1],'text':cells[2],'answer':answer})
    if len(questions)<10:raise RuntimeError('讀不到足夠題目，請確認 Excel 欄位為「序號、課程名稱、題目、答案」。')
    return questions

def build(content,source):
    questions=parse_xlsx(content)
    digest=hashlib.sha256(json.dumps(questions,ensure_ascii=False,sort_keys=True).encode()).hexdigest()[:12]
    data={'version':'題庫版號 '+digest,'updated':dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).strftime('%Y-%m-%d %H:%M（臺灣時間）'),'source':source,'questions':questions}
    path=ROOT/'index.html';html=path.read_text(encoding='utf-8')
    a=html.find(START);b=html.find(END,a)
    if a<0 or b<0:raise RuntimeError('找不到題庫資料區塊')
    old=json.loads(html[a+len(START):b]) if '__QUESTION_DATA__' not in html[a:b] else {}
    if old.get('questions')==questions:
        print('題目沒有變動，不更新網頁。')
        return
    payload=json.dumps(data,ensure_ascii=False,separators=(',',':')).replace('<','\\u003c')
    html=html[:a+len(START)]+payload+html[b:]
    path.write_text(html,encoding='utf-8')
    print(f'更新完成：{len(questions)} 題，版本 {digest}')

if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('--file',help='本機 Excel 路徑')
    parser.add_argument('--url',default=os.getenv('QUESTION_SOURCE_URL',''),help='Excel 下載連結或含 Excel 連結的公開網頁')
    args=parser.parse_args()
    if args.file:
        content=Path(args.file).read_bytes();source=Path(args.file).name
    elif args.url:
        content,source=get_xlsx(args.url)
    else:raise SystemExit('請提供 --file 或 --url，或設定 QUESTION_SOURCE_URL。')
    build(content,source)
