#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Instagram 運用レポート Excel 生成スクリプト

スクショから拾った数値を JSON にまとめて渡すと、見やすい Excel レポートを生成します。
（このスクリプト自体は数値計算とExcel整形だけを担当。スクショの読取り・所見の文章は
 Claude 側で行い、JSON に入れて渡す想定です）

使い方:
    python3 scripts/generate_report.py data.json -o report.xlsx

JSON の形式は templates/report_input.example.json を参照。
最低限 client と period があれば動きます（無い項目は自動でスキップ）。
"""
import argparse
import json
import sys
from datetime import datetime

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---- 配色（落ち着いたブランドカラー） ----
C_MAIN = "1F2A44"      # 濃紺（見出し）
C_ACCENT = "C9A227"    # ゴールド（アクセント）
C_LIGHT = "F2F4F8"     # 薄グレー（縞）
C_WHITE = "FFFFFF"
C_POS = "1B7F4B"       # プラス（緑）
C_NEG = "C0392B"       # マイナス（赤）

THIN = Side(style="thin", color="D0D5DD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def f_title(size=16, color=C_MAIN, bold=True):
    return Font(name="メイリオ", size=size, bold=bold, color=color)


def f_text(size=11, color="222222", bold=False):
    return Font(name="メイリオ", size=size, bold=bold, color=color)


def f_white(size=11, bold=True):
    return Font(name="メイリオ", size=size, bold=bold, color=C_WHITE)


def fill(color):
    return PatternFill("solid", fgColor=color)


def cell(ws, coord, value, font=None, bg=None, align=None, fmt=None, border=False):
    c = ws[coord]
    c.value = value
    if font:
        c.font = font
    if bg:
        c.fill = fill(bg)
    if align:
        c.alignment = align
    if fmt:
        c.number_format = fmt
    if border:
        c.border = BORDER
    return c


CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")


def pct(a, b):
    """増減率(%) 。b が 0 や None なら None。"""
    try:
        if not b:
            return None
        return (a - b) / b * 100
    except (TypeError, ZeroDivisionError):
        return None


# --------------------------------------------------------------------------
# サマリーシート
# --------------------------------------------------------------------------
def build_summary(wb, data):
    ws = wb.active
    ws.title = "サマリー"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    for col in "BCDEF":
        ws.column_dimensions[col].width = 18

    # ヘッダーバナー
    ws.merge_cells("B2:F2")
    cell(ws, "B2", f"Instagram 運用レポート", f_white(18), C_MAIN, CENTER)
    ws.row_dimensions[2].height = 36
    ws.merge_cells("B3:F3")
    client = data.get("client", "")
    period = data.get("period", "")
    cell(ws, "B3", f"{client}　|　対象期間: {period}", f_text(11, C_WHITE), C_ACCENT, CENTER)
    ws.row_dimensions[3].height = 22

    cur = data.get("account_summary", {}) or {}
    prev = data.get("previous_summary", {}) or {}

    # KPI 定義: (キー, ラベル, 単位, 整数表示か)
    kpis = [
        ("followers_end", "フォロワー数", "", True),
        ("followers_change", "フォロワー増減", "", True),
        ("reach", "リーチ", "", True),
        ("impressions", "インプレッション", "", True),
        ("profile_visits", "プロフィールアクセス", "", True),
        ("website_taps", "リンククリック", "", True),
        ("engagement_rate", "エンゲージメント率", "%", False),
    ]

    cell(ws, "B5", "■ アカウント全体サマリー", f_title(13), align=LEFT)

    # テーブルヘッダー
    head = ["指標", "今期", "前期", "前期比"]
    r = 6
    for i, h in enumerate(head):
        col = get_column_letter(2 + i)
        cell(ws, f"{col}{r}", h, f_white(11), C_MAIN, CENTER, border=True)
    ws.row_dimensions[r].height = 22

    r = 7
    for key, label, unit, is_int in kpis:
        if key not in cur:
            continue
        v = cur.get(key)
        pv = prev.get(key)
        cell(ws, f"B{r}", label, f_text(11, bold=True), C_LIGHT, LEFT, border=True)
        num_fmt = "#,##0" if is_int else '0.0"%"'
        cell(ws, f"C{r}", v, f_text(11), None, RIGHT, num_fmt, border=True)
        cell(ws, f"D{r}", pv if pv is not None else "—", f_text(11, "888888"),
             None, RIGHT, num_fmt if pv is not None else None, border=True)
        # 前期比
        p = pct(v, pv) if (pv is not None) else None
        if p is None:
            cell(ws, f"E{r}", "—", f_text(11, "888888"), None, RIGHT, border=True)
        else:
            arrow = "▲" if p >= 0 else "▼"
            col = C_POS if p >= 0 else C_NEG
            cell(ws, f"E{r}", f"{arrow} {abs(p):.1f}%", f_text(11, col, bold=True),
                 None, RIGHT, border=True)
        ws.row_dimensions[r].height = 20
        r += 1

    # フォロワー推移グラフ
    trend = data.get("follower_trend") or []
    if len(trend) >= 2:
        gr = r + 2
        cell(ws, f"B{gr}", "■ フォロワー推移", f_title(13), align=LEFT)
        dr = gr + 1
        cell(ws, f"B{dr}", "日付", f_white(11), C_MAIN, CENTER, border=True)
        cell(ws, f"C{dr}", "フォロワー数", f_white(11), C_MAIN, CENTER, border=True)
        start = dr + 1
        for i, pt in enumerate(trend):
            cell(ws, f"B{start+i}", pt.get("date", ""), f_text(10), None, CENTER, border=True)
            cell(ws, f"C{start+i}", pt.get("followers"), f_text(10), None, RIGHT, "#,##0", border=True)
        end = start + len(trend) - 1

        chart = LineChart()
        chart.title = "フォロワー推移"
        chart.height = 7
        chart.width = 16
        chart.style = 2
        chartdata = Reference(ws, min_col=3, min_row=dr, max_row=end)
        cats = Reference(ws, min_col=2, min_row=start, max_row=end)
        chart.add_data(chartdata, titles_from_data=True)
        chart.set_categories(cats)
        chart.y_axis.numFmt = "#,##0"
        ws.add_chart(chart, f"E{gr+1}")

    return ws


# --------------------------------------------------------------------------
# 投稿別シート
# --------------------------------------------------------------------------
def build_posts(wb, data):
    posts = data.get("posts") or []
    if not posts:
        return
    ws = wb.create_sheet("投稿別")
    ws.sheet_view.showGridLines = False

    cols = [
        ("date", "投稿日", 12, "@"),
        ("type", "種別", 10, "@"),
        ("title", "投稿内容", 30, "@"),
        ("reach", "リーチ", 11, "#,##0"),
        ("plays", "再生数", 11, "#,##0"),
        ("likes", "いいね", 10, "#,##0"),
        ("comments", "コメント", 10, "#,##0"),
        ("saves", "保存", 10, "#,##0"),
        ("shares", "シェア", 10, "#,##0"),
        ("er", "ER(%)", 10, '0.0"%"'),
    ]

    cell(ws, "A1", "■ 投稿別パフォーマンス", f_title(13), align=LEFT)
    hr = 2
    for i, (_, label, width, _) in enumerate(cols):
        col = get_column_letter(1 + i)
        ws.column_dimensions[col].width = width
        cell(ws, f"{col}{hr}", label, f_white(11), C_MAIN, CENTER, border=True)
    ws.row_dimensions[hr].height = 24

    r = hr + 1
    for idx, p in enumerate(posts):
        # エンゲージメント率 = (いいね+コメント+保存+シェア)/リーチ*100
        eng = sum(p.get(k, 0) or 0 for k in ("likes", "comments", "saves", "shares"))
        reach = p.get("reach") or 0
        er = (eng / reach * 100) if reach else None
        row_vals = {**p, "er": er}
        bg = C_WHITE if idx % 2 == 0 else C_LIGHT
        for i, (key, _, _, fmt) in enumerate(cols):
            col = get_column_letter(1 + i)
            v = row_vals.get(key)
            al = LEFT if key in ("title", "type") else (CENTER if key == "date" else RIGHT)
            cell(ws, f"{col}{r}", v if v is not None else "—",
                 f_text(10), bg, al, fmt if v is not None else None, border=True)
        r += 1

    # リーチ棒グラフ（上位が見えるよう投稿順）
    last = r - 1
    if last > hr:
        chart = BarChart()
        chart.type = "col"
        chart.title = "投稿別リーチ"
        chart.height = 8
        chart.width = 20
        chart.style = 10
        ref = Reference(ws, min_col=4, min_row=hr, max_row=last)  # reach 列
        cats = Reference(ws, min_col=1, min_row=hr + 1, max_row=last)
        chart.add_data(ref, titles_from_data=True)
        chart.set_categories(cats)
        chart.legend = None
        chart.y_axis.numFmt = "#,##0"
        ws.add_chart(chart, f"A{r + 2}")


# --------------------------------------------------------------------------
# 所見・改善提案シート
# --------------------------------------------------------------------------
def build_insights(wb, data):
    findings = data.get("findings") or []
    actions = data.get("actions") or []
    next_plan = data.get("next_plan") or []
    if not (findings or actions or next_plan):
        return
    ws = wb.create_sheet("所見・改善提案")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 90

    r = 2

    def section(title, items, accent=C_MAIN):
        nonlocal r
        if not items:
            return
        ws.merge_cells(f"B{r}:B{r}")
        cell(ws, f"B{r}", title, f_white(12), accent, LEFT)
        ws.row_dimensions[r].height = 24
        r += 1
        for it in items:
            cell(ws, f"B{r}", f"・{it}", f_text(11), C_LIGHT if (r % 2 == 0) else C_WHITE, LEFT)
            ws.row_dimensions[r].height = max(20, (len(str(it)) // 40 + 1) * 18)
            r += 1
        r += 1

    section("■ 今期の所見（良かった点／課題）", findings)
    section("■ 改善提案", actions, C_ACCENT)
    section("■ 次月のアクションプラン", next_plan)


def main():
    ap = argparse.ArgumentParser(description="Instagram運用レポートExcel生成")
    ap.add_argument("input", help="入力JSONファイル")
    ap.add_argument("-o", "--output", help="出力xlsxパス", default=None)
    args = ap.parse_args()

    with open(args.input, encoding="utf-8") as f:
        data = json.load(f)

    wb = Workbook()
    build_summary(wb, data)
    build_posts(wb, data)
    build_insights(wb, data)

    out = args.output
    if not out:
        client = data.get("client", "report").replace(" ", "")
        stamp = datetime.now().strftime("%Y%m%d")
        out = f"{client}_インスタレポート_{stamp}.xlsx"
    wb.save(out)
    print(f"[OK] レポートを生成しました: {out}")


if __name__ == "__main__":
    try:
        main()
    except FileNotFoundError as e:
        print(f"[ERROR] ファイルが見つかりません: {e}", file=sys.stderr)
        sys.exit(1)
    except json.JSONDecodeError as e:
        print(f"[ERROR] JSONの形式が不正です: {e}", file=sys.stderr)
        sys.exit(1)
