#!/usr/bin/env python3
"""
AIRワーク求人作成スクリプト
- ひな形フォルダのExcelをコピー
- H列(職種名)・O列(仕事内容)・BF列(キャッチコピー)をClaudeが編集
- 作成求人フォルダに保存
"""

import os
import shutil
import glob
import json
import re
from datetime import datetime
from pathlib import Path
import openpyxl
import anthropic

# ========== 設定 ==========
BASE_DIR = Path.home() / "Desktop" / "AIRワーク求人作成"
HINAGATA_DIR = BASE_DIR / "ひな形"
SAKUSEI_DIR = BASE_DIR / "作成求人"

# 編集対象列（1始まり）
COL_TITLE = 8    # H列: 職種名
COL_DESC = 15    # O列: 仕事内容
COL_SUBTITLE = 58  # BF列: キャッチコピー

# Anthropic クライアント
client = anthropic.Anthropic()


def find_latest_excel(folder: Path) -> Path:
    """フォルダ内の最新Excelファイルを取得"""
    files = list(folder.glob("*.xlsx")) + list(folder.glob("*.xls"))
    if not files:
        raise FileNotFoundError(f"Excelファイルが見つかりません: {folder}")
    return max(files, key=lambda f: f.stat().st_mtime)


def copy_to_sakusei(src: Path, instruction: str) -> Path:
    """ひな形をコピーして作成求人フォルダに保存"""
    SAKUSEI_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = SAKUSEI_DIR / f"求人_{timestamp}.xlsx"
    shutil.copy2(src, dst)
    print(f"✅ コピー完了: {dst.name}")
    return dst


def get_cell_value(ws, row, col):
    """セルの値を取得（None→空文字）"""
    val = ws.cell(row=row, column=col).value
    return str(val) if val is not None else ""


def edit_with_claude(title: str, description: str, subtitle: str, instruction: str) -> dict:
    """ClaudeAPIを使ってH・O・BF列を編集"""
    prompt = f"""あなたは求人作成の専門家です。
以下の既存求人情報を元に、指示に従ってH列・O列・BF列を書き直してください。

【既存情報】
職種名(H列): {title}
仕事内容(O列): {description}
キャッチコピー(BF列): {subtitle}

【編集指示】
{instruction}

【出力形式】
以下のJSON形式のみで出力してください。前置き・解説は不要です。
{{
  "title": "新しい職種名",
  "description": "新しい仕事内容",
  "subtitle": "新しいキャッチコピー"
}}

【注意事項】
- 仕事内容は既存の情報（給与・勤務地・福利厚生など）を活かしつつ、指示のターゲット層に刺さる文章にしてください
- キャッチコピーは30文字以内で魅力的に
- 職種名は20文字以内で具体的に
"""

    message = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}]
    )

    raw = message.content[0].text.strip()

    # JSON部分を抽出
    match = re.search(r'\{.*\}', raw, re.DOTALL)
    if not match:
        raise ValueError(f"JSON形式で返答がありませんでした:\n{raw}")

    return json.loads(match.group())


def process_excel(filepath: Path, instruction: str):
    """Excelを開いて各行を編集・保存"""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    max_row = ws.max_row
    data_rows = list(range(2, max_row + 1))  # 1行目はヘッダー

    if not data_rows:
        print("⚠️ データ行がありません")
        return

    print(f"\n📝 編集対象: {len(data_rows)}件")
    print(f"📌 指示: {instruction}\n")

    for i, row in enumerate(data_rows, 1):
        title = get_cell_value(ws, row, COL_TITLE)
        description = get_cell_value(ws, row, COL_DESC)
        subtitle = get_cell_value(ws, row, COL_SUBTITLE)

        if not title and not description:
            print(f"  行{row}: データなし → スキップ")
            continue

        print(f"  [{i}/{len(data_rows)}] 行{row} 編集中: {title[:20]}...")

        result = edit_with_claude(title, description, subtitle, instruction)

        ws.cell(row=row, column=COL_TITLE).value = result.get("title", title)
        ws.cell(row=row, column=COL_DESC).value = result.get("description", description)
        ws.cell(row=row, column=COL_SUBTITLE).value = result.get("subtitle", subtitle)

        print(f"    ✅ 職種名: {result.get('title', '')}")
        print(f"    ✅ キャッチコピー: {result.get('subtitle', '')}")

    wb.save(filepath)
    print(f"\n💾 保存完了: {filepath}")


def main():
    print("=" * 50)
    print("  AIRワーク 求人作成ツール（Cowork版）")
    print("=" * 50)

    # ひな形フォルダの確認
    if not HINAGATA_DIR.exists():
        print(f"❌ ひな形フォルダが見つかりません: {HINAGATA_DIR}")
        print("フォルダを作成してExcelを配置してください")
        return

    # 最新Excelを取得
    try:
        src_file = find_latest_excel(HINAGATA_DIR)
        print(f"\n📂 ひな形ファイル: {src_file.name}")
    except FileNotFoundError as e:
        print(f"❌ {e}")
        return

    # 編集指示を入力
    print("\n💬 編集指示を入力してください")
    print("例: 20代未経験の方が応募したくなるように作成してください")
    print("-" * 40)
    instruction = input("指示: ").strip()

    if not instruction:
        print("❌ 指示が入力されていません")
        return

    # ひな形をコピー
    dst_file = copy_to_sakusei(src_file, instruction)

    # Claudeで編集・保存
    process_excel(dst_file, instruction)

    print("\n" + "=" * 50)
    print(f"🎉 完了！")
    print(f"📁 保存先: {dst_file}")
    print("=" * 50)


if __name__ == "__main__":
    main()
