"""テスト用の小さな Excel を作る（openpyxl が必要。アプリ本体は使わない）"""
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "使う動画"
ws.append(["配信日", "サイト", "種類", "動画タイトル", "長さ", "リンク"])
ws.append(["2019/02/10", "YouTube", "全編", "テストの配信", "3:10:53", "開く"])
ws["F2"].hyperlink = "https://www.youtube.com/watch?v=cI7DbhRnQZo"
ws.append(["2018/07/14", "ニコニコ", "配信 2/5", "ニコニコの配信", "約23分", "開く"])
ws["F3"].hyperlink = "https://www.nicovideo.jp/watch/sm33525477"

ws = wb.create_sheet("全曲タイムテーブル")
ws.append(["配信日", "時間", "終了時間", "曲名", "原曲の歌手", "その場面へ", "ドラゴンボールの曲", "メモ（歌った人・不確かな点など）"])
rows = [
    ("2019/02/10", "00:03:55", "", "最初の曲", "A", "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=235s", None),
    ("2019/02/10", "00:29:39", "", "ドラゴンボールメドレー", "", "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=1779s", "◯"),
    ("2019/02/10", "（不明）", "", "└ ロマンティックあげるよ", "", "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=1779s", "◯"),
    ("2019/02/10", "00:40:00", "0:44:10", "最初の曲", "A", "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=2400s", None),
    ("2018/07/14", "00:04:27", "", "でてこいとびきりZENKAIパワー!", "MANNA", "https://www.nicovideo.jp/watch/sm33525477?from=267", "◯"),
]
fill = PatternFill("solid", fgColor="FFF7F9FC")
for i, (date, t, end, title, artist, link, db) in enumerate(rows, start=2):
    ws.append([date, t, end or None, title, artist, "開く", db, None])
    ws.cell(i, 6).hyperlink = link
    for c in range(1, 9):
        ws.cell(i, c).fill = fill
        ws.cell(i, c).font = Font(name="Arial", size=10)
    ws.cell(i, 3).number_format = "@"

ws = wb.create_sheet("ドラゴンボールの曲")
ws.append(["配信日", "曲名", "歌った人", "動画内の時間", "終了時間", "その場面へ", "メモ"])
ws.append(["2019/02/10", "ドラゴンボールメドレー", "加藤純一", "29:39", None, "開く", None])
ws["F2"].hyperlink = "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=1779s"
ws.append(["2018/07/14", "でてこいとびきりZENKAIパワー!", "加藤純一", "4:27", None, "開く", None])
ws["F3"].hyperlink = "https://www.nicovideo.jp/watch/sm33525477?from=267"
wb.save(sys.argv[1])
