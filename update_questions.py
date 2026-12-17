#!/usr/bin/env python3
"""Fetch the official PCC civil quality-management question bank and refresh index.html."""
import argparse
import datetime as dt
import hashlib
import io
import json
import os
from pathlib import Path
import re
import sys
from urllib.parse import urljoin, urlparse, urlencode

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from bs4 import BeautifulSoup
import openpyxl

ROOT = Path(__file__).resolve().parent
START = '<script id="question-data" type="application/json">'
END = '</script>'

# Default source supplied for the 115-01 civil-engineering class.
DEFAULT_SOURCE_URL = (
    "https://pcic.pcc.gov.tw/pwc-web/api/service/qua-qtrain-open-exam/download?"
    + urlencode({
        "choose": "土建",
        "qtClassName": "公共工程品質管理訓練班(土建)【115年1月起適用】",
        "fileType": "xlsx",
    })
)
USER_AGENT = "Mozilla/5.0 (compatible; PCCQuestionBankUpdater/2.1)"

def make_session():
    """Retry temporary network/server failures before declaring sync failed."""
    retry = Retry(
        total=5, connect=5, read=3, status=4,
        backoff_factor=2,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset(["GET"]),
        respect_retry_after_header=True,
        raise_on_status=False,
    )
    session = requests.Session()
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update({"User-Agent": USER_AGENT})
    return session



def get_xlsx(url):
    if not url or not url.strip():
        raise RuntimeError(
            "題庫來源網址為空。請在 GitHub Actions Variables 設定 QUESTION_SOURCE_URL，"
            "或確認程式內建的官方預設網址。"
        )
    session = make_session()
    try:
        response = session.get(url.strip(), timeout=(30, 120))
        response.raise_for_status()
    except requests.RequestException as exc:
        raise RuntimeError(f"連線或下載官方題庫失敗：{exc}") from exc

    if response.content[:2] == b"PK":
        return response.content, response.url

    # Some versions of the public portal may return a landing page with an XLSX link.
    soup = BeautifulSoup(response.content, "html.parser")
    links = []
    for anchor in soup.select("a[href]"):
        href = urljoin(response.url, anchor.get("href"))
        if urlparse(href).path.lower().endswith((".xlsx", ".xlsm")):
            label = (anchor.get_text(" ", strip=True) + " " + href).lower()
            score = sum(word in label for word in ("土建", "品管", "品質管理", "題庫", "測驗"))
            links.append((score, href))

    if not links:
        content_type = response.headers.get("Content-Type", "未知")
        preview = re.sub(r"\s+", " ", response.text[:300]) if response.text else ""
        raise RuntimeError(
            "官方下載網址回傳的內容不是 Excel，且頁面內找不到 .xlsx/.xlsm 下載連結。"
            f" HTTP={response.status_code}，Content-Type={content_type}，"
            f"回應摘要={preview!r}。請確認官方 API 網址、課程名稱及 fileType 參數。"
        )

    links.sort(key=lambda item: item[0], reverse=True)
    file_url = links[0][1]
    try:
        file_response = session.get(file_url, timeout=(30, 120))
        file_response.raise_for_status()
    except requests.RequestException as exc:
        raise RuntimeError(f"找到 Excel 連結但下載失敗：{exc}") from exc

    if file_response.content[:2] != b"PK":
        raise RuntimeError(
            "下載連結回傳的內容不是有效 XLSX/XLSM（缺少 ZIP/PK 檔頭）；"
            "可能是登入頁、錯誤訊息或官方下載格式已變更。"
        )
    return file_response.content, file_response.url


def parse_xlsx(content):
    try:
        book = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    except Exception as exc:
        raise RuntimeError(f"Excel 無法開啟：{exc}") from exc

    questions = []
    header_found = False
    header_row = None
    try:
        for sheet in book.worksheets:
            for row_number, row in enumerate(sheet.iter_rows(values_only=True), start=1):
                cells = [str(v).strip() if v is not None else "" for v in row]
                normalized = [re.sub(r"\s+", "", value) for value in cells]
                # Find the required columns even if the workbook has title rows or extra columns.
                required = ["序號", "課程名稱", "題目", "答案"]
                positions = []
                for heading in required:
                    try:
                        positions.append(normalized.index(heading))
                    except ValueError:
                        positions = []
                        break
                if positions:
                    header_found = True
                    header_row = row_number
                    for data_row in sheet.iter_rows(min_row=row_number + 1, values_only=True):
                        values = [
                            str(data_row[pos]).strip() if pos < len(data_row) and data_row[pos] is not None else ""
                            for pos in positions
                        ]
                        try:
                            ident = int(float(values[0]))
                        except (ValueError, TypeError):
                            continue
                        answer_text = values[3].upper().replace("（", "(").replace("）", ")").strip()
                        match = re.search(r"\b([ABCD])\b", answer_text)
                        answer = match.group(1) if match else ""
                        if answer not in ("A", "B", "C", "D") or not values[2]:
                            continue
                        questions.append({
                            "id": ident,
                            "unit": values[1],
                            "text": values[2],
                            "answer": answer,
                        })
                    if questions:
                        break
            if questions:
                break
    finally:
        book.close()

    if not header_found:
        raise RuntimeError(
            "Excel 找不到必要欄位標題：序號、課程名稱、題目、答案。"
            "請檢查官方 Excel 欄位是否已改版。"
        )
    if len(questions) < 10:
        raise RuntimeError(
            f"Excel 標題列第 {header_row} 列已找到，但只解析出 {len(questions)} 題；"
            "為避免錯誤覆蓋現有題庫，已停止更新。"
        )
    return questions


def build(content, source):
    questions = parse_xlsx(content)
    digest = hashlib.sha256(
        json.dumps(questions, ensure_ascii=False, sort_keys=True).encode("utf-8")
    ).hexdigest()[:12]
    now_tw = dt.datetime.now(dt.timezone(dt.timedelta(hours=8)))
    data = {
        "version": "題庫版號 " + digest,
        "updated": now_tw.strftime("%Y-%m-%d %H:%M（臺灣時間）"),
        "source": source,
        "questions": questions,
    }

    path = ROOT / "index.html"
    if not path.exists():
        raise RuntimeError("找不到 index.html；請確認 GitHub Actions 已 checkout 正確的專案。")
    html = path.read_text(encoding="utf-8")
    start = html.find(START)
    end = html.find(END, start)
    if start < 0 or end < 0:
        raise RuntimeError("index.html 找不到 question-data 題庫資料區塊。")

    existing_text = html[start + len(START):end]
    try:
        old = json.loads(existing_text)
    except json.JSONDecodeError:
        old = {}

    if old.get("questions") == questions:
        print(f"官方題庫下載及解析成功：{len(questions)} 題；內容沒有變動，不需提交。")
        return False

    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    updated_html = html[:start + len(START)] + payload + html[end:]

    # Atomic replacement: a failed write cannot leave a partially-written website file.
    temp_path = path.with_suffix(".html.tmp")
    temp_path.write_text(updated_html, encoding="utf-8")
    temp_path.replace(path)
    print(f"題庫更新成功：{len(questions)} 題，版本 {digest}，來源 {source}")
    return True


def main():
    parser = argparse.ArgumentParser(description="更新公共工程品質管理（土建）官方題庫")
    parser.add_argument("--file", help="本機 Excel 檔案路徑")
    parser.add_argument("--url", help="官方 Excel 下載網址或含 Excel 連結的公開網頁")
    args = parser.parse_args()

    if args.file:
        file_path = Path(args.file)
        if not file_path.is_file():
            raise RuntimeError(f"指定的 Excel 檔案不存在：{file_path}")
        content = file_path.read_bytes()
        source = file_path.name
    else:
        url = args.url or os.getenv("QUESTION_SOURCE_URL") or DEFAULT_SOURCE_URL
        print("開始下載官方土建品管題庫……")
        content, source = get_xlsx(url)

    build(content, source)


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"ERROR: {error}", file=sys.stderr)
        sys.exit(1)
