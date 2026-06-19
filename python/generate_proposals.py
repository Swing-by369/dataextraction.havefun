#!/usr/bin/env python3
"""
営業提案AIジェネレーター（ローカルPC・Excel版）

target_companies_list.xlsx を読み込み、各企業のホームページを取得して、
Claude API で「想定されるIT課題」と「提案アイデア3つ」を生成し、
sales_proposals.xlsx に保存します。

使い方:
    1. pip install -r requirements.txt
    2. 環境変数に APIキーをセット:  export ANTHROPIC_API_KEY="sk-ant-..."
    3. python generate_proposals.py target_companies_list.xlsx
詳しくは python/README.md を参照してください。
"""

import os
import re
import sys
import json
import time

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font

# ===== 設定 =====
SELF_HOMEPAGE_URL = "https://swing-by369.github.io/homepage.havefun/"
SELF_COMPANY_PROFILE = (
    "当社は「AI導入支援」と「システム開発（業務システム・Web開発・自動化）」を主力サービスとする会社です。"
    "生成AIの業務活用、社内データ活用、DX推進、既存業務の自動化・効率化などを得意としています。"
)
CLAUDE_MODEL = "claude-sonnet-4-6"   # 高品質: claude-opus-4-8 / 低コスト: claude-haiku-4-5-20251001
MAX_PAGE_CHARS = 6000
OUT_HEADERS = ["想定されるIT課題", "提案アイデア①", "提案アイデア②", "提案アイデア③", "ステータス"]

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; SalesProposalBot/1.0)"}


def fetch_page_text(url: str) -> str:
    """URLのページを取得し、タグを除いたテキストを返す。"""
    resp = requests.get(url, timeout=20, headers=HEADERS)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    text = re.sub(r"\s+", " ", soup.get_text(separator=" ")).strip()
    return text[:MAX_PAGE_CHARS]


def build_self_info() -> str:
    try:
        homepage = fetch_page_text(SELF_HOMEPAGE_URL)
    except Exception:
        homepage = "（ホームページを取得できませんでした）"
    return SELF_COMPANY_PROFILE + "\n\n【自社ホームページの内容（料金・サービス）】\n" + homepage


def analyze_company(api_key: str, company: str, url: str, page_text: str, self_info: str) -> dict:
    """Claude API でIT課題と提案アイデア3つを生成する。"""
    prompt = (
        "あなたは法人向けITソリューションの優秀な営業コンサルタントです。\n"
        "以下の「自社情報」を提案の軸として、「営業先企業」に対する営業提案の骨子を作成してください。\n\n"
        "====================\n"
        "【自社情報（この会社のサービスを売り込みます）】\n" + self_info + "\n\n"
        "====================\n"
        "【営業先企業】\n"
        f"企業名: {company}\nURL: {url}\n"
        "--- ホームページから取得したテキスト ---\n"
        + (page_text or "（テキストを取得できませんでした。企業名から推測してください）") + "\n"
        "====================\n\n"
        "次の2点を、営業先企業の事業内容を踏まえて具体的に作成してください。\n"
        "1. この企業が抱えていそうな「想定されるIT課題」（2〜3文で具体的に）\n"
        "2. 自社が提案できる「具体的な提案アイデア」を3つ（各1〜2文。自社サービスと結びつけ、相手のメリットが分かるように）\n\n"
        '必ず以下のJSON形式のみで出力してください（前後に説明文や ``` を付けないこと）:\n'
        '{"it_issues": "想定されるIT課題の文章", "ideas": ["提案アイデア1", "提案アイデア2", "提案アイデア3"]}'
    )

    resp = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
        },
        data=json.dumps({
            "model": CLAUDE_MODEL,
            "max_tokens": 1200,
            "messages": [{"role": "user", "content": prompt}],
        }),
        timeout=120,
    )
    if resp.status_code != 200:
        raise RuntimeError(f"Claude APIエラー (HTTP {resp.status_code}): {resp.text[:200]}")

    text = resp.json()["content"][0]["text"]
    return parse_result(text)


def parse_result(text: str) -> dict:
    s = text.strip()
    m = re.search(r"```(?:json)?\s*([\s\S]*?)```", s)
    if m:
        s = m.group(1).strip()
    start, end = s.find("{"), s.rfind("}")
    if start >= 0 and end > start:
        s = s[start:end + 1]
    try:
        obj = json.loads(s)
        ideas = obj.get("ideas", [])
        return {"it_issues": str(obj.get("it_issues", "")).strip(),
                "ideas": [str(x).strip() for x in ideas] if isinstance(ideas, list) else []}
    except json.JSONDecodeError:
        return {"it_issues": text.strip(), "ideas": []}


def detect_layout(ws):
    """見出し行・企業名列・URL列を自動検出する（1始まりの行/列番号を返す）。"""
    for r in range(1, min(ws.max_row, 15) + 1):
        name_col = url_col = None
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").lower()
            if name_col is None and any(k in val for k in ("company_name", "企業名", "会社名")):
                name_col = c
            if url_col is None and any(k in val for k in ("url", "ホームページ", "サイト")):
                url_col = c
        if name_col and url_col:
            return r, name_col, url_col
    raise RuntimeError("「企業名」と「URL」の見出しが見つかりませんでした。")


def main():
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        sys.exit("環境変数 ANTHROPIC_API_KEY が設定されていません。 export ANTHROPIC_API_KEY='sk-ant-...' を実行してください。")

    in_path = sys.argv[1] if len(sys.argv) > 1 else "target_companies_list.xlsx"
    out_path = sys.argv[2] if len(sys.argv) > 2 else "sales_proposals.xlsx"

    wb = openpyxl.load_workbook(in_path)
    ws = wb.worksheets[0]
    header_row, name_col, url_col = detect_layout(ws)

    # 出力列を見出し行の右に追加
    base = ws.max_column
    out_cols = {}
    for i, h in enumerate(OUT_HEADERS):
        c = base + 1 + i
        cell = ws.cell(header_row, c)
        cell.value = h
        cell.font = Font(bold=True)
        out_cols[h] = c

    self_info = build_self_info()

    for r in range(header_row + 1, ws.max_row + 1):
        company = str(ws.cell(r, name_col).value or "").strip()
        url = str(ws.cell(r, url_col).value or "").strip()
        if not url:
            continue
        print(f"[処理中] {company} ({url})")
        try:
            page_text = fetch_page_text(url)
        except Exception as e:
            print(f"  ページ取得失敗: {e} → 企業名から推測します")
            page_text = ""
        try:
            result = analyze_company(api_key, company, url, page_text, self_info)
            ws.cell(r, out_cols["想定されるIT課題"]).value = result["it_issues"]
            ws.cell(r, out_cols["提案アイデア①"]).value = result["ideas"][0] if len(result["ideas"]) > 0 else ""
            ws.cell(r, out_cols["提案アイデア②"]).value = result["ideas"][1] if len(result["ideas"]) > 1 else ""
            ws.cell(r, out_cols["提案アイデア③"]).value = result["ideas"][2] if len(result["ideas"]) > 2 else ""
            ws.cell(r, out_cols["ステータス"]).value = "完了"
            print("  完了")
        except Exception as e:
            ws.cell(r, out_cols["ステータス"]).value = f"エラー: {e}"
            print(f"  エラー: {e}")
        time.sleep(1)  # APIへの配慮

    wb.save(out_path)
    print(f"\n✅ 保存しました: {out_path}")


if __name__ == "__main__":
    main()
