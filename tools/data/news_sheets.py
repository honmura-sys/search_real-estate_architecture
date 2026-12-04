"""data/news.csv と data/updates.csv を Excel のシートにする。"""
import csv, os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
F = "Arial"; thin = Side(style="thin", color="BFBFBF"); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
H = PatternFill("solid", fgColor="1F3864")

def _sheet(wb, title, path, widths, link_col, note):
    if not os.path.exists(path): return
    rows = list(csv.reader(open(path, encoding="utf-8-sig")))
    head, body = rows[0], rows[1:]
    body.sort(key=lambda r: (r[0], r[5] if len(r) > 5 else ""), reverse=True)
    w = wb.create_sheet(title)
    c = w.cell(1, 1, note); c.font = Font(name=F, size=9, color="595959")
    for j, v in enumerate(head + ["確認"], 1):
        c = w.cell(2, j, v); c.font = Font(name=F, bold=True, color="FFFFFF", size=10); c.fill = H; c.border = bd
    for i, r in enumerate(body, 3):
        for j, v in enumerate(r + [""], 1):
            c = w.cell(i, j, v); c.border = bd; c.font = Font(name=F, size=10); c.alignment = Alignment(wrap_text=(j == 4 or j == 3), vertical="top")
            if j == link_col and v:
                c.hyperlink = v; c.value = "開く"; c.font = Font(name=F, size=10, color="0563C1", underline="single")
        w.cell(i, len(head) + 1).fill = PatternFill("solid", fgColor="FFF2CC")
    for j, wd in enumerate(widths + [7], 1): w.column_dimensions[get_column_letter(j)].width = wd
    w.freeze_panes = "A3"; w.auto_filter.ref = f"A2:{get_column_letter(len(head)+1)}{len(body)+2}"

def add(wb, root):
    _sheet(wb, "ニュース（自動収集）", os.path.join(root, "data", "news.csv"), [11, 11, 22, 60, 18, 11, 8], 7,
           "毎週、Googleニュースの見出しとリンクを自動で集めた一覧（新しい順）。利用条件上、個人の閲覧用。社外に配布しないこと。")
    _sheet(wb, "公的資料の更新（自動収集）", os.path.join(root, "data", "updates.csv"), [11, 22, 60, 8, 10], 4,
           "日銀・財務局・労働局・国交省のページで、キーワードに合う新しいリンクを記録（新しい順）。「初回取得」は最初の実行時にあったもの。")
