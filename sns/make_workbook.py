"""投稿管理Excel(投稿管理.xlsx)のひな形を作る。既にファイルがあれば上書きしない。"""
import datetime as dt
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).resolve().parent / "投稿管理.xlsx"
FONT = "Yu Gothic"
STATES = ["ネタ", "下書き", "確認済み", "予約済み", "投稿済み"]
LAST = 300  # 入力規則や数式を用意しておく最終行
HEAD = ["No", "状態", "投稿予定日", "表紙タイトル", "キー・関数", "手順1", "手順2", "手順3",
        "まとめ", "投稿文", "ハッシュタグ", "YouTubeタイトル"]
TAGS = "#Excel #エクセル #時短術 #仕事術 #事務職"

# 表紙, キー・関数, 手順1〜3, まとめ, 投稿文, YouTubeタイトル
POSTS = [
    ("名前の分割、\nまだ手入力？", "Ctrl + E", "隣の列に、1件目だけ「姓」を手で入力する", "すぐ下のセルを選ぶ", "Ctrl + E を押すと、残りが一気に埋まる",
     "規則性のあるデータなら一瞬。結果は必ず目で確認！", "氏名から姓だけ取り出す作業、1件ずつ打っていませんか？\nフラッシュフィルなら1件入力するだけです。Excel 2013以降で使えます。", "名前の分割が一瞬で終わるCtrl+E"),
    ("表を作ったら、\n最初にこれ", "Ctrl + T", "表の中のセルを1つ選ぶ", "Ctrl + T を押す", "見出しの有無を確認してOKを押す",
     "色分けもフィルターも自動。行を足しても表が広がる！", "表をテーブルにすると、色分け、フィルター、数式のコピーが自動になります。", "表を作ったら最初に押すCtrl+T"),
    ("列を足したら\nVLOOKUPが壊れた", "XLOOKUP", "=XLOOKUP( に続けて、探したい値を選ぶ", "探す列を選ぶ", "返してほしい列を選んで Enter",
     "列番号を数えなくてOK。列を足しても壊れにくい！", "VLOOKUPの「何列目か」を数える作業から卒業できます。\nXLOOKUPはExcel 2021以降、またはMicrosoft 365で使えます。", "VLOOKUPが壊れる人はXLOOKUPへ"),
    ("SUM、手で\n打ってませんか？", "Alt + Shift + =", "合計を出したいセルを選ぶ", "Alt + Shift + = を押す", "範囲を確認して Enter",
     "縦も横もこれだけ。途中に空白があるときは範囲に注意！", "オートSUMのショートカットです。\n日本語キーボードのWindowsでの押し方です。", "合計を一瞬で出すショートカット"),
    ("今日の日付、\n打つの禁止", "Ctrl + ;", "日付を入れたいセルを選ぶ", "Ctrl + ; で今日の日付が入る", "Ctrl + : なら今の時刻が入る",
     "TODAY関数と違い、明日開いても日付が変わらない！", "日報や受付簿など、記録として日付を残したいときに便利です。", "今日の日付を一瞬で入れる方法"),
    ("フィルターを\nメニューから探す人へ", "Ctrl + Shift + L", "表の中のセルを1つ選ぶ", "Ctrl + Shift + L を押す", "もう一度押すと解除される",
     "絞り込みの解除もれ対策にも使える！", "フィルターのオンとオフを同じキーで切り替えられます。", "フィルターはCtrl+Shift+Lで一発"),
    ("右クリックから\n書式設定、遅い", "Ctrl + 1", "書式を変えたいセルを選ぶ", "Ctrl + 1 を押す", "表示形式・罫線・配置をまとめて変更する",
     "1はテンキーではなく、文字キー側の1を押す！", "セルの書式設定を一発で開くショートカットです。", "書式設定を一瞬で開くCtrl+1"),
    ("コピーしたら\n数式がズレた", "F4", "数式の中の、固定したいセル番地にカーソルを置く", "F4 を押すと $A$1 の形になる", "そのままコピーしても参照がズレない",
     "押すたびに、行だけ・列だけの固定に切り替わる！", "絶対参照の $ は手で打たなくて大丈夫です。\nノートPCでは Fn + F4 の場合があります。", "数式のコピーがズレる原因はこれ"),
    ("空白セル、\n1個ずつ埋めてる？", "Ctrl + Enter", "範囲を選び、Ctrl + G →「セル選択」→「空白セル」", "そのまま、入れたい文字を入力する", "Ctrl + Enter で全部の空白に入る",
     "「未回答」や「0」をまとめて入れたいときに！", "空白セルだけを選んで、一括で入力するワザです。", "空白セルをまとめて埋める方法"),
    ("#N/A だらけの\n表を提出しない", "IFERROR", "元の数式の前に =IFERROR( を付ける", "数式の後ろに ,\"該当なし\") を付ける", "エラーの代わりに「該当なし」が出る",
     "数式ミスも隠れるので、正しく動いてから付ける！", "エラー表示を、読める言葉に置き換えます。", "#N/Aを消してきれいな表にする"),
]


def setup(ws, headers, widths):
    ws.append(headers)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="14532D")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"


def body(ws, rows, wrap=True):
    line = Border(bottom=Side(style="thin", color="D9DED9"))
    for row in rows:
        for c in row:
            c.font = Font(name=FONT, size=10)
            c.alignment = Alignment(vertical="top", wrap_text=wrap)
            c.border = line


def build(path=OUT):
    wb = Workbook()
    ws = wb.active
    ws.title = "投稿管理"
    setup(ws, HEAD, [5, 11, 13, 24, 18, 30, 30, 30, 32, 44, 26, 32])
    day = dt.date(2027, 1, 4)  # 月・水・金
    for i, p in enumerate(POSTS):
        cover, key, s1, s2, s3, end, text, yt = p
        date = day + dt.timedelta(days=i // 3 * 7 + i % 3 * 2)
        ws.append([i + 1, "下書き", date, cover, key, s1, s2, s3, end, text, TAGS, yt])
    body(ws, ws.iter_rows(min_row=2, max_row=len(POSTS) + 1))
    # 「=」で始まる手順が数式にならないよう、文章の列は文字列で固定する
    for row in ws.iter_rows(min_row=2, max_row=LAST, min_col=4, max_col=12):
        for c in row:
            c.number_format = "@"
            if c.value is not None:
                c.data_type = "s"
    for (c,) in ws.iter_rows(min_row=2, max_row=LAST, min_col=3, max_col=3):
        c.number_format = "yyyy/mm/dd"
    dv = DataValidation(type="list", formula1='"' + ",".join(STATES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"B2:B{LAST}")
    for state, color in {"確認済み": "FEF3C7", "予約済み": "DBEAFE", "投稿済み": "DCFCE7"}.items():
        ws.conditional_formatting.add(
            f"B2:B{LAST}", FormulaRule(formula=[f'$B2="{state}"'], fill=PatternFill("solid", bgColor=color)))
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:L{LAST}"

    an = wb.create_sheet("数字の記録")
    setup(an, ["No", "媒体", "記録日", "タイトル", "再生・リーチ", "いいね", "保存", "コメント",
               "フォロワー増", "保存率", "反応率"], [6, 13, 13, 30, 14, 10, 10, 10, 13, 10, 10])
    for r in range(2, LAST + 1):
        an[f"D{r}"] = f'=IF(A{r}="","",IFERROR(SUBSTITUTE(VLOOKUP(A{r},投稿管理!$A$2:$D${LAST},4,FALSE),CHAR(10),""),"No が見つかりません"))'
        an[f"J{r}"] = f'=IF(N(E{r})=0,"",G{r}/E{r})'
        an[f"K{r}"] = f'=IF(N(E{r})=0,"",(F{r}+G{r}+H{r})/E{r})'
        an[f"C{r}"].number_format = "yyyy/mm/dd"
        an[f"J{r}"].number_format = an[f"K{r}"].number_format = "0.0%"
    dv2 = DataValidation(type="list", formula1='"Instagram,YouTube"', allow_blank=True)
    an.add_data_validation(dv2)
    dv2.add(f"B2:B{LAST}")
    body(an, an.iter_rows(min_row=2, max_row=LAST, max_col=11), wrap=False)

    su = wb.create_sheet("まとめ")
    setup(su, ["項目", "Instagram", "YouTube"], [26, 16, 16])
    rng = lambda col: f"数字の記録!${col}$2:${col}${LAST}"
    for label, col in [("記録した投稿数", None), ("再生・リーチ合計", "E"), ("いいね合計", "F"),
                       ("保存合計", "G"), ("フォロワー増 合計", "I")]:
        su.append([label] + [f"=COUNTIF({rng('B')},{c}$1)" if col is None else
                             f"=SUMIF({rng('B')},{c}$1,{rng(col)})" for c in "BC"])
    su.append(["保存率", '=IF(B3=0,"",B5/B3)', "（YouTubeは対象外）"])
    body(su, su.iter_rows(min_row=2), wrap=False)
    for r in range(2, 7):
        su[f"B{r}"].number_format = su[f"C{r}"].number_format = "#,##0"
    su["B7"].number_format = "0.0%"

    st = wb.create_sheet("設定")
    setup(st, ["項目", "値", "説明"], [18, 24, 56])
    for r in [("アカウント名", "@your_account", "画像の下に入る名前"),
              ("メインカラー", "#14532D", "背景の色(#に続けて6けた)"),
              ("アクセントカラー", "#FACC15", "目立たせる色(#に続けて6けた)"),
              ("最後の一言", "保存して、明日使ってみてね", "最後の画像に入る一言")]:
        st.append(r)
    body(st, st.iter_rows(min_row=2))
    wb.save(path)


if __name__ == "__main__":
    if OUT.exists():
        sys.exit(f"{OUT.name} は既にあります。作り直す場合は、先に名前を変えるか移動してください。")
    build()
    print(f"作成しました: {OUT}")
