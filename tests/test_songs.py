"""
単体テスト（Python の標準機能だけで動く）：
  python3 -m unittest discover -s tests
書き出した Excel の中身の確認だけは openpyxl を使う（無ければその確認は飛ばす）。
"""
import os
import shutil
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

import songs  # noqa: E402
import xlsxio  # noqa: E402

SAMPLE = os.path.join(HERE, "fixtures", "sample.xlsx")

try:
    import openpyxl
except ImportError:  # アプリ本体は openpyxl なしで動く
    openpyxl = None


class TimeTest(unittest.TestCase):
    def test_parse(self):
        self.assertEqual(songs.parse_time("4:27"), 267)
        self.assertEqual(songs.parse_time("1:23:45"), 5025)
        self.assertEqual(songs.parse_time("00:00:05"), 5)
        self.assertEqual(songs.parse_time("83"), 83)
        self.assertEqual(songs.parse_time("１：０２"), 62)  # 全角でも読める
        self.assertIsNone(songs.parse_time("（不明）"))
        self.assertIsNone(songs.parse_time("1:75"))
        self.assertIsNone(songs.parse_time(""))

    def test_tenths(self):
        self.assertEqual(songs.parse_time("4:27.3"), 267.3)
        self.assertEqual(songs.parse_time("00:04:27.25"), 267.3)
        self.assertEqual(songs.parse_time("4:27.0"), 267)
        self.assertEqual(songs.format_time(267.3, "00:04:27"), "00:04:27.3")
        self.assertEqual(songs.format_time(267.3, "4:27"), "4:27.3")
        self.assertEqual(songs.format_time(267.0, "4:27"), "4:27")
        self.assertEqual(songs.format_time(59.96, "4:27"), "1:00")
        self.assertEqual(songs.tenths(1.04), 1)
        self.assertEqual(songs._with_time("https://www.youtube.com/watch?v=cI7DbhRnQZo", 240.9), "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=240s")

    def test_format_like_start(self):
        self.assertEqual(songs.format_time(1779, "00:29:39"), "00:29:39")
        self.assertEqual(songs.format_time(267, "4:27"), "4:27")
        self.assertEqual(songs.format_time(4000, "4:27"), "1:06:40")  # 1 時間を超えたら時まで
        self.assertEqual(songs.format_time(4000, "1:09:10"), "1:06:40")


class VideoTest(unittest.TestCase):
    def test_video_of(self):
        v = songs.video_of("https://www.youtube.com/watch?v=cI7DbhRnQZo&t=235s")
        self.assertEqual((v["kind"], v["id"], v["key"]), ("youtube", "cI7DbhRnQZo", "youtube:cI7DbhRnQZo"))
        self.assertEqual(songs.video_of("https://youtu.be/cI7DbhRnQZo?t=3")["key"], "youtube:cI7DbhRnQZo")
        n = songs.video_of("https://www.nicovideo.jp/watch/sm33525477?from=267")
        self.assertEqual((n["kind"], n["id"]), ("niconico", "sm33525477"))
        self.assertIsNone(songs.video_of(None))


class LoadTest(unittest.TestCase):
    def test_load(self):
        d = songs.load_songs(SAMPLE)
        self.assertTrue(d["hasEndColumn"])
        self.assertEqual(len(d["songs"]), 5)
        self.assertEqual([v["key"] for v in d["videos"]], ["youtube:cI7DbhRnQZo", "niconico:sm33525477"])
        self.assertEqual(d["videos"][0]["title"], "テストの配信")
        first = d["songs"][0]
        self.assertEqual((first["start"], first["title"], first["row"]), (235, "最初の曲", 2))
        # 同じ配信で同じ曲名は 2 回目として別の印
        self.assertEqual(d["songs"][3]["key"], "2019/02/10|最初の曲|2")
        self.assertIsNone(d["songs"][2]["start"])  # （不明）
        self.assertTrue(d["songs"][1]["dragonball"])
        # Excel にすでにある終了時間を拾う
        self.assertEqual(d["existing"], {"2019/02/10|最初の曲|2": 2650})

    def test_missing_sheet(self):
        with self.assertRaises(xlsxio.XlsxError):
            xlsxio.read_sheet(SAMPLE, "無いシート")


class ExportTest(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.src = os.path.join(self.dir, "a.xlsx")
        shutil.copy(SAMPLE, self.src)

    def tearDown(self):
        shutil.rmtree(self.dir)

    def export(self, ends, starts=None):
        d = songs.load_songs(self.src)
        edits, counts, links = songs.export_edits(self.src, d["songs"], ends, starts or {})
        out = os.path.join(self.dir, "out.xlsx")
        xlsxio.write_cells(self.src, out, edits, links)
        return out, counts

    def test_end_times(self):
        k = songs.song_key
        out, counts = self.export(
            {
                k("2019/02/10", "最初の曲", 1): 470,
                k("2019/02/10", "ドラゴンボールメドレー", 1): 2050,
                k("2018/07/14", "でてこいとびきりZENKAIパワー!", 1): 520,
                k("2019/02/10", "最初の曲", 2): None,  # アプリで消した → 空にする
            }
        )
        self.assertEqual(counts["終了時間"], 3)
        self.assertEqual(counts["「ドラゴンボールの曲」シートの終了時間"], 2)
        # アプリ（標準機能だけ）で読み直せる
        d = songs.load_songs(out)
        self.assertEqual(d["existing"], {k("2019/02/10", "最初の曲", 1): 470, k("2019/02/10", "ドラゴンボールメドレー", 1): 2050, k("2018/07/14", "でてこいとびきりZENKAIパワー!", 1): 520})
        rows = {r["row"]: r["cells"] for r in xlsxio.read_sheet(out, "全曲タイムテーブル")}
        self.assertEqual(rows[2]["終了時間"], "00:07:50")  # 開始時間と同じ書き方
        self.assertEqual(rows[5].get("終了時間", ""), "")
        db = {r["row"]: r["cells"] for r in xlsxio.read_sheet(out, "ドラゴンボールの曲")}
        self.assertEqual(db[2]["終了時間"], "34:10")
        self.assertEqual(db[3]["終了時間"], "8:40")
        if openpyxl:
            ws = openpyxl.load_workbook(out)["全曲タイムテーブル"]
            # 書式・リンクはそのまま
            self.assertEqual(ws["C2"].fill.fgColor.rgb, "FFF7F9FC")
            self.assertEqual(ws["C2"].font.name, "Arial")
            self.assertEqual(ws["F2"].hyperlink.target, "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=235s")
            self.assertEqual(ws["D2"].value, "最初の曲")

    def test_start_times_and_links(self):
        k = songs.song_key
        out, counts = self.export(
            {},
            {
                k("2019/02/10", "最初の曲", 1): 240,
                k("2019/02/10", "└ ロマンティックあげるよ", 1): 1815,  # （不明）だった曲
                k("2018/07/14", "でてこいとびきりZENKAIパワー!", 1): 265,
            },
        )
        self.assertEqual(counts["直した開始時間"], 3)
        rows = {r["row"]: r for r in xlsxio.read_sheet(out, "全曲タイムテーブル")}
        self.assertEqual(rows[2]["cells"]["時間"], "00:04:00")
        self.assertEqual(rows[4]["cells"]["時間"], "00:30:15")
        self.assertEqual(rows[2]["links"]["その場面へ"], "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=240s")
        self.assertEqual(rows[6]["links"]["その場面へ"], "https://www.nicovideo.jp/watch/sm33525477?from=265")
        # 開始時間を直していない行のリンクはそのまま
        self.assertEqual(rows[3]["links"]["その場面へ"], "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=1779s")
        db = {r["row"]: r for r in xlsxio.read_sheet(out, "ドラゴンボールの曲")}
        self.assertEqual(db[3]["cells"]["動画内の時間"], "4:25")
        self.assertEqual(db[3]["links"]["その場面へ"], "https://www.nicovideo.jp/watch/sm33525477?from=265")
        # 書き出したものを取り込み直しても、記録とのつながりは同じ（印に開始時間を含まない）
        d = songs.load_songs(out)
        self.assertEqual([s["key"] for s in d["songs"]], [s["key"] for s in songs.load_songs(self.src)["songs"]])
        if openpyxl:
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb["全曲タイムテーブル"]["F2"].hyperlink.target, "https://www.youtube.com/watch?v=cI7DbhRnQZo&t=240s")

    def test_no_end_column(self):
        if not openpyxl:
            self.skipTest("openpyxl が無い")
        wb = openpyxl.load_workbook(self.src)
        wb["全曲タイムテーブル"].delete_cols(3)
        wb.save(self.src)
        d = songs.load_songs(self.src)
        self.assertFalse(d["hasEndColumn"])
        with self.assertRaises(xlsxio.XlsxError):
            songs.export_edits(self.src, d["songs"], {})


class MatchFilesTest(unittest.TestCase):
    videos = [
        {"key": "youtube:cI7DbhRnQZo", "kind": "youtube", "id": "cI7DbhRnQZo", "date": "2019/02/10"},
        {"key": "niconico:sm33525477", "kind": "niconico", "id": "sm33525477", "date": "2018/07/14"},
        {"key": "niconico:sm33525478", "kind": "niconico", "id": "sm33525478", "date": "2018/07/14"},
        {"key": "youtube:AAAAAAAAAAA", "kind": "youtube", "id": "AAAAAAAAAAA", "date": "2020/1/5"},
    ]

    def test_by_id(self):
        files = ["配信 [cI7DbhRnQZo].mp4", "sm335254770.mp4", "パート1 sm33525477.mp4", "xcI7DbhRnQZo.mp4"]
        m = songs.match_video_files(self.videos, files)
        self.assertEqual(m["youtube:cI7DbhRnQZo"], "配信 [cI7DbhRnQZo].mp4")
        self.assertEqual(m["niconico:sm33525477"], "パート1 sm33525477.mp4")
        self.assertNotIn("niconico:sm33525478", m)

    def test_by_date_only_when_unique(self):
        files = ["2020-01-05 配信.mp4", "20180714 ニコ.mp4"]
        m = songs.match_video_files(self.videos, files)
        self.assertEqual(m["youtube:AAAAAAAAAAA"], "2020-01-05 配信.mp4")
        self.assertNotIn("niconico:sm33525477", m)  # 同じ日に 2 本あるので決めない

    def test_manual(self):
        files = ["a.mp4", "配信 [cI7DbhRnQZo].mp4"]
        m = songs.match_video_files(self.videos, files, {"youtube:cI7DbhRnQZo": None, "niconico:sm33525477": "a.mp4", "niconico:sm33525478": "消えた.mp4"})
        self.assertNotIn("youtube:cI7DbhRnQZo", m)  # 「使わない」を選んだ
        self.assertEqual(m["niconico:sm33525477"], "a.mp4")
        self.assertNotIn("niconico:sm33525478", m)


if __name__ == "__main__":
    unittest.main()


def _data(ends, starts=None):
    """sync_with_excel に渡す形（曲の key → Excel の終了時間・開始時間）"""
    starts = starts or {}
    keys = sorted(set(ends) | set(starts))
    return {"songs": [{"key": k, "start": starts.get(k)} for k in keys], "existing": {k: v for k, v in ends.items() if v is not None}}


class SyncTest(unittest.TestCase):
    def test_first_time_takes_excel_when_no_record(self):
        p = {"ends": {"b": 50, "c": 7}, "starts": {}}
        n = songs.sync_with_excel(p, "a.xlsx", 1.0, _data({"a": 10, "b": 20, "c": None}))
        # 前の版の記録：Excel に時間がある曲は Excel に合わせる。Excel が空の曲はアプリのまま
        self.assertEqual(p["ends"], {"a": 10, "b": 20, "c": 7})
        self.assertEqual(n, 1)

    def test_first_time_empty_record_takes_excel(self):
        # 前の版の「元に戻す」で空（None）になった記録は、Excel の値に戻す
        p = {"ends": {"a": None}, "starts": {}}
        n = songs.sync_with_excel(p, "a.xlsx", 1.0, _data({"a": 10}))
        self.assertEqual(p["ends"], {"a": 10})
        self.assertEqual(n, 1)

    def test_same_file_keeps_app_record(self):
        p = {"ends": {}, "starts": {}}
        songs.sync_with_excel(p, "a.xlsx", 1.0, _data({"a": 10}))
        p["ends"]["a"] = 12  # アプリで直した
        n = songs.sync_with_excel(p, "a.xlsx", 1.0, _data({"a": 10}))
        self.assertEqual(p["ends"]["a"], 12)
        self.assertEqual(n, 0)

    def test_new_excel_changed_value_wins(self):
        p = {"ends": {}, "starts": {"a": 5}}
        songs.sync_with_excel(p, "a.xlsx", 1.0, _data({"a": 10, "b": 20, "c": 30}, {"a": 4}))
        p["ends"]["b"] = 21  # アプリで直した（Excel では直していない）
        p["ends"]["c"] = None  # アプリで消した
        # ほかで直した Excel を読み込む：a の終了と開始を直し、c に時間を入れ直した
        n = songs.sync_with_excel(p, "a.xlsx", 2.0, _data({"a": 11, "b": 20, "c": 33}, {"a": 6}))
        self.assertEqual(p["ends"], {"a": 11, "b": 21, "c": 33})
        self.assertNotIn("a", p["starts"])  # Excel の開始時間を使う
        self.assertEqual(n, 3)

    def test_new_excel_cleared_value_stops_record(self):
        p = {"ends": {}, "starts": {}}
        songs.sync_with_excel(p, "a.xlsx", 1.0, _data({"a": 10}))
        songs.sync_with_excel(p, "a.xlsx", 2.0, _data({"a": None}))
        self.assertNotIn("a", p["ends"])

    def test_exported_values_are_not_seen_as_changes(self):
        p = {"ends": {}, "starts": {}}
        songs.sync_with_excel(p, "a.xlsx", 1.0, _data({"a": None, "b": None}))
        p["ends"].update({"a": 10, "b": 20})  # アプリで記録して書き出した
        songs.mark_exported(p)
        p["ends"]["a"] = 12  # 書き出したあとにアプリで直した
        # 書き出した Excel をほかで直して（b だけ）読み込む
        songs.sync_with_excel(p, "a_終了時間入り.xlsx", 3.0, _data({"a": 10, "b": 25}))
        self.assertEqual(p["ends"], {"a": 12, "b": 25})
