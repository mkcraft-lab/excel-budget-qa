"""
備品・消耗品費データ品質チェックスクリプト
============================================
目的：
  Excelで管理している備品・消耗品の予算データに対して、
  データ品質の問題を自動検出し、レポートを出力する。
"""

import pandas as pd
from openpyxl import load_workbook
from datetime import datetime

FILE_PATH = "sample_budget.xlsx"
BUDGET_WARNING_RATIO = 0.05  # 乖離5%以上で警告


def check_price_list(wb):
    """【チェック1】商品価格表：データ型・計算エラーの検出"""
    print("\n" + "="*50)
    print("【チェック1】商品価格表 データ品質チェック")
    print("="*50)

    ws = wb["商品価格表"]
    issues = []

    for row in ws.iter_rows(min_row=3, values_only=True):
        name, qty, price, unit_price = row[0], row[1], row[2], row[3]
        if not name:
            continue

        if qty is not None and not isinstance(qty, (int, float)):
            issues.append({
                "商品名": name,
                "問題": f"入り数が数値でない → 「{qty}」",
                "影響": "#VALUE!エラー：単価計算が不可"
            })
        if qty is None and price is not None:
            issues.append({
                "商品名": name,
                "問題": "入り数が空欄",
                "影響": "#DIV/0!エラー：ゼロ除算が発生"
            })

    if issues:
        print(f"⚠️  {len(issues)} 件の問題を検出\n")
        for i, issue in enumerate(issues, 1):
            print(f"  [{i}] {issue['商品名']}")
            print(f"      問題：{issue['問題']}")
            print(f"      影響：{issue['影響']}\n")
    else:
        print("✅ 問題なし")

    return issues


def check_monthly_budget(wb):
    """【チェック2】月次執行状況：予算乖離・未入力の検出"""
    print("\n" + "="*50)
    print("【チェック2】月次執行状況 予算乖離チェック")
    print("="*50)

    ws = wb["月次執行状況"]
    issues = []
    count = 0

    for row in ws.iter_rows(min_row=4, values_only=True):
        month, budget, actual = row[0], row[1], row[2]
        if not isinstance(month, str) or "月" not in str(month):
            continue
        count += 1

        if actual is None:
            issues.append({"月": month, "問題": "実績未入力", "予算": f"{budget:,.0f}円", "実績": "－"})
            continue

        ratio = (actual - budget) / budget
        if abs(ratio) >= BUDGET_WARNING_RATIO:
            direction = "超過" if ratio > 0 else "節約"
            issues.append({
                "月": month,
                "問題": f"予算乖離 {abs(ratio)*100:.1f}%（{direction}）",
                "予算": f"{budget:,.0f}円",
                "実績": f"{actual:,.0f}円",
                "差額": f"{actual - budget:+,.0f}円"
            })

    print(f"  チェック対象：{count}ヶ月分\n")
    if issues:
        print(f"⚠️  {len(issues)} 件の問題を検出\n")
        for i, issue in enumerate(issues, 1):
            print(f"  [{i}] {issue['月']}　{issue['問題']}")
            print(f"      予算：{issue.get('予算')}　実績：{issue.get('実績')}", end="")
            print(f"　差額：{issue['差額']}" if "差額" in issue else "")
            print()
    else:
        print("✅ 全月、乖離5%未満")

    return issues


def check_basic_info(wb):
    """【チェック3】基本情報：必須項目の存在確認"""
    print("\n" + "="*50)
    print("【チェック3】基本情報 必須項目チェック")
    print("="*50)

    ws = wb["基本情報"]
    required = {"年間予算", "月間予算上限", "事業所名"}
    found = set()

    for row in ws.iter_rows(values_only=True):
        for cell in row:
            if cell in required:
                found.add(cell)

    missing = required - found
    if missing:
        print(f"⚠️  未設定項目：{', '.join(missing)}")
    else:
        print("✅ 必須項目はすべて設定済み")

    return list(missing)


def main():
    print("=" * 50)
    print("  備品・消耗品費データ品質チェックレポート")
    print(f"  実行日時：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 50)

    try:
        wb = load_workbook(FILE_PATH, data_only=True)
        print(f"\n✅ ファイル読み込み成功（シート数：{len(wb.sheetnames)}）")
    except Exception as e:
        print(f"❌ 読み込みエラー：{e}")
        return

    all_issues = []
    all_issues += check_price_list(wb)
    all_issues += check_monthly_budget(wb)
    all_issues += check_basic_info(wb)

    print("\n" + "="*50)
    print("【サマリー】")
    print("="*50)
    if all_issues:
        print(f"⚠️  合計 {len(all_issues)} 件の問題が検出されました。")
    else:
        print("✅ すべてのチェックをパスしました。")
    print()


if __name__ == "__main__":
    main()
