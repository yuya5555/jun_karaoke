"""
曲の一覧の作り方と、終了時間の書き出し（Excel のどのセルに何を書くか）。
Excel の読み書きそのものは xlsxio.py。
"""
from __future__ import annotations

import math
import os
import re
import unicodedata
from urllib.parse import parse_qs, urlparse

import xlsxio

SHEET_ALL = "全曲タイムテーブル"
SHEET_DB = "ドラゴンボールの曲"
SHEET_VIDEOS = "使う動画"
END_HEADER = "終了時間"

# ------------------------------------------------------------------ 時間


def tenths(sec: float) -> int | float:
    """0.1 秒単位に丸める。ちょうどの秒なら int（JSON や表示がすっきりするように）"""
    v = math.floor(max(0.0, float(sec)) * 10 + 0.5 + 1e-9) / 10  # 四捨五入（round は .5 を偶数側に寄せるため使わない）
    return int(v) if v == int(v) else v


def parse_time(text: str | None) -> int | float | None:
    """'4:27' → 267、'1:23:45' → 5025、'00:00:05' → 5、'83' → 83、'4:27.3' → 267.3。読めなければ None"""
    if text is None:
        return None
    s = unicodedata.normalize("NFKC", str(text)).strip()
    if not s:
        return None
    if re.fullmatch(r"\d+(\.\d+)?", s):
        return tenths(float(s))
    m = re.fullmatch(r"(?:(\d+):)?(\d{1,2}):(\d{1,2})(\.\d+)?", s)
    if not m:
        return None
    h = int(m.group(1) or 0)
    mi, se = int(m.group(2)), int(m.group(3))
    if se >= 60 or (m.group(1) is not None and mi >= 60):
        return None
    return tenths(h * 3600 + mi * 60 + se + float(m.group(4) or 0))


def format_time(sec: float, like: str | None = None) -> str:
    """秒 → 文字。like（同じ行の開始時間の書き方）に合わせる。0.1 秒があれば「4:27.3」のように付ける"""
    d = math.floor(max(0.0, float(sec)) * 10 + 0.5 + 1e-9)
    whole, frac = divmod(d, 10)
    h, rest = divmod(whole, 3600)
    m, s = divmod(rest, 60)
    tail = f".{frac}" if frac else ""
    like = unicodedata.normalize("NFKC", like or "").strip()
    if re.fullmatch(r"\d{2}:\d{2}:\d{2}(\.\d+)?", like):
        return f"{h:02d}:{m:02d}:{s:02d}{tail}"
    if re.fullmatch(r"\d{1,2}:\d{2}(\.\d+)?", like) and h == 0:
        return f"{m}:{s:02d}{tail}"
    return f"{h}:{m:02d}:{s:02d}{tail}"


# ------------------------------------------------------------------ 動画のリンク


def video_of(url: str | None) -> dict | None:
    """
    リンクから動画を見分ける。
    {"key": 同じ動画をまとめる印, "kind": "youtube" | "niconico" | "other", "id": 動画 ID, "url": 時間指定を外したリンク}
    """
    if not url:
        return None
    try:
        u = urlparse(url)
    except ValueError:
        return None
    host = (u.hostname or "").lower()
    if host.endswith("youtube.com") or host == "youtu.be":
        vid = None
        if host == "youtu.be":
            vid = u.path.strip("/").split("/")[0]
        elif u.path == "/watch":
            vid = (parse_qs(u.query).get("v") or [None])[0]
        else:
            m = re.match(r"/(?:live|shorts|embed)/([\w-]+)", u.path)
            vid = m.group(1) if m else None
        if vid and re.fullmatch(r"[\w-]{6,20}", vid):
            return {"key": f"youtube:{vid}", "kind": "youtube", "id": vid, "url": f"https://www.youtube.com/watch?v={vid}"}
    if host.endswith("nicovideo.jp") or host == "nico.ms":
        m = re.search(r"((?:sm|so|nm|lv)\d+)", u.path)
        if m:
            vid = m.group(1)
            return {"key": f"niconico:{vid}", "kind": "niconico", "id": vid, "url": f"https://www.nicovideo.jp/watch/{vid}"}
    base = f"{u.scheme}://{u.netloc}{u.path}"
    return {"key": f"other:{base}", "kind": "other", "id": None, "url": base}


# ------------------------------------------------------------------ 曲の一覧


def _norm_title(t: str) -> str:
    t = unicodedata.normalize("NFKC", t or "")
    t = t.replace("└", "").strip()
    return re.sub(r"\s+", "", t).lower()


def song_key(date: str, title: str, n: int) -> str:
    """
    記録を結び付ける印：配信日・曲名・その配信の中で何回目の同じ曲名か。
    開始時間は含めない（開始時間を記録して書き出しても、記録とのつながりが切れないように）。
    """
    return f"{date.strip()}|{title.strip()}|{n}"


def load_songs(path: str) -> dict:
    """
    Excel から曲の一覧と動画の一覧を作る。
    戻り値：{"songs": [...], "videos": [...], "hasEndColumn": bool, "existing": {key: 秒}}
    """
    rows = xlsxio.read_sheet(path, SHEET_ALL)
    titles: dict[str, dict] = {}
    try:
        for r in xlsxio.read_sheet(path, SHEET_VIDEOS):
            v = video_of(r["links"].get("リンク"))
            if v:
                titles[v["key"]] = {"title": r["cells"].get("動画タイトル", ""), "kind": r["cells"].get("種類", "")}
    except xlsxio.XlsxError:
        pass  # 「使う動画」シートが無くても動く（動画名が日付だけになる）

    songs = []
    videos: dict[str, dict] = {}
    existing: dict[str, int] = {}
    seen: dict[tuple[str, str], int] = {}
    for r in rows:
        c = r["cells"]
        date = c.get("配信日", "").strip()
        start_text = c.get("時間", "").strip()
        title = c.get("曲名", "").strip()
        if not title and not start_text:
            continue
        link = next((u for u in r["links"].values() if u), None)
        v = video_of(link)
        n = seen.get((date, title), 0) + 1
        seen[(date, title)] = n
        key = song_key(date, title, n)
        song = {
            "key": key,
            "row": r["row"],
            "date": date,
            "start": parse_time(start_text),
            "startText": start_text,
            "title": title,
            "artist": c.get("原曲の歌手", "").strip(),
            "dragonball": bool(c.get("ドラゴンボールの曲", "").strip()),
            "memo": c.get("メモ（歌った人・不確かな点など）", c.get("メモ", "")).strip(),
            "link": link,
            "video": v["key"] if v else None,
        }
        songs.append(song)
        end = parse_time(c.get(END_HEADER))
        if end is not None:
            existing[key] = end
        if v and v["key"] not in videos:
            info = titles.get(v["key"], {})
            videos[v["key"]] = {
                **v,
                "date": date,
                "title": info.get("title", ""),
                "label": info.get("kind", ""),
            }
    headers = xlsxio.header_columns(path, SHEET_ALL)
    return {"songs": songs, "videos": list(videos.values()), "hasEndColumn": END_HEADER in headers, "existing": existing}


# ------------------------------------------------------------------ Excel と記録を合わせる


def sync_with_excel(progress: dict, name: str, mtime: float, data: dict) -> int:
    """
    読み込んだ Excel の時間と、アプリの記録（progress の ends / starts）を合わせる。取り込んだ曲の数を返す。

    progress["excel"] には、前回このアプリが見た Excel の時間（と書き出した時間）を覚えておく。
    - 前回と同じ Excel（名前と更新時刻が同じ）：まだ記録の無い終了時間だけ取り込む（アプリで直したものを優先）
    - 別の Excel・直された Excel：前回から値が変わっている曲は、ほかで直したものとして Excel の値を正とする。
      変わっていない曲は、アプリの記録を優先する
    - 前回の様子が分からない（この仕組みより前の記録）：Excel に時間がある曲は Excel の値を取り込む
      （前の版では古い記録が Excel より優先されていたため、一度だけ Excel に合わせ直す）
    """
    ends: dict = progress["ends"]
    starts: dict = progress["starts"]
    snap = progress.get("excel")
    if not isinstance(snap, dict):
        snap = None
    ex_ends = {s["key"]: data["existing"].get(s["key"]) for s in data["songs"]}
    ex_starts = {s["key"]: s["start"] for s in data["songs"]}
    taken = 0
    same_file = snap is not None and snap.get("name") == name and snap.get("mtime") == mtime
    base_e = snap.get("ends") if snap and isinstance(snap.get("ends"), dict) else {}
    base_s = snap.get("starts") if snap and isinstance(snap.get("starts"), dict) else {}
    for k, v in ex_ends.items():
        if same_file or snap is None or k not in base_e:
            if v is not None and (k not in ends or (snap is None and ends[k] != v)):
                if k in ends:
                    taken += 1  # 古い記録を Excel の値に合わせ直した
                ends[k] = v
        elif v != base_e[k]:
            if v is None:
                ends.pop(k, None)  # Excel で消された：アプリの記録もやめる（書き出しで触らない）
            else:
                ends[k] = v
            taken += 1
    if not same_file and snap is not None:
        for k, v in ex_starts.items():
            if k in base_s and v != base_s[k] and k in starts:
                starts.pop(k)  # Excel で開始時間が直された：Excel のものを使う
                taken += 1
    progress["excel"] = {"name": name, "mtime": mtime, "ends": ex_ends, "starts": ex_starts}
    return taken


def mark_exported(progress: dict) -> None:
    """書き出した時間を「Excel にある時間」として覚える（書き出した Excel を読み込んでも、直したものと見なさない）"""
    snap = progress.get("excel")
    if not isinstance(snap, dict):
        return
    for field in ("ends", "starts"):
        base = snap.setdefault(field, {})
        for k, v in progress[field].items():
            if field == "starts" and v is None:
                continue
            base[k] = v


# ------------------------------------------------------------------ 書き出し


def _with_time(url: str | None, sec: float) -> str | None:
    """リンクの再生開始位置を sec 秒に変える（YouTube の t=、ニコニコの from=）。変えられなければ None
    リンクは秒単位なので、0.1 秒は切り捨てる（歌い出しより少し前から始まるように）"""
    sec = int(max(0.0, float(sec)))
    if not url:
        return None
    v = video_of(url)
    if not v or v["kind"] == "other":
        return None
    if v["kind"] == "youtube":
        return f"{v['url']}&t={sec}s"
    return f"{v['url']}?from={sec}"


def export_edits(
    path: str,
    songs: list[dict],
    ends: dict[str, int | None],
    starts: dict[str, int | None] | None = None,
) -> tuple[dict[str, dict[str, str]], dict[str, int], dict[str, dict[str, str]]]:
    """
    Excel に書くセル（シート名 → {セル番地: 文字}）、書いた数（説明 → 曲数）、
    書きかえるリンク（シート名 → {セル番地: 新しいリンク}）を返す。
    - 全曲タイムテーブル：各曲の行の「終了時間」。開始時間を記録した曲は「時間」とその行のリンクの再生開始位置も
    - ドラゴンボールの曲：配信日と開始時間（と曲名）が同じ曲の行の「終了時間」（と「動画内の時間」・リンク）。シートや列が無ければ飛ばす
    ends に無い曲のセルは触らない（Excel に直接書いたものを消さない）。アプリで消した曲（値が None）は空にする。
    開始時間は、記録が無い（または消した）曲は Excel のまま。
    """
    starts = starts or {}
    edits: dict[str, dict[str, str]] = {}
    links: dict[str, dict[str, str]] = {}
    counts: dict[str, int] = {}
    cols = xlsxio.header_columns(path, SHEET_ALL)
    if END_HEADER not in cols:
        raise xlsxio.XlsxError(f"「{SHEET_ALL}」シートに「{END_HEADER}」の列がありません。1 行目に「{END_HEADER}」という見出しの列を作ってください")
    col = cols[END_HEADER]
    e: dict[str, str] = {}
    n = 0
    for s in songs:
        if s["key"] not in ends:
            continue
        end = ends[s["key"]]
        e[f"{col}{s['row']}"] = format_time(end, s["startText"]) if end is not None else ""
        if end is not None:
            n += 1
    # 記録した開始時間：「時間」の列と、その行のリンクの再生開始位置
    start_col = cols.get("時間")
    link_cols = [c for name, c in cols.items() if name in ("その場面へ", "リンク")]
    ns = 0
    for s in songs:
        st = starts.get(s["key"])
        if st is None or not start_col:
            continue
        e[f"{start_col}{s['row']}"] = format_time(st, s["startText"] if parse_time(s["startText"]) is not None else "00:00:00")
        ns += 1
        new = _with_time(s["link"], st)
        if new:
            for lc in link_cols:
                links.setdefault(SHEET_ALL, {})[f"{lc}{s['row']}"] = new
    edits[SHEET_ALL] = e
    counts["終了時間"] = n
    counts["直した開始時間"] = ns

    try:
        db_cols = xlsxio.header_columns(path, SHEET_DB)
        db_rows = xlsxio.read_sheet(path, SHEET_DB)
    except xlsxio.XlsxError:
        return edits, counts, links
    if END_HEADER not in db_cols:
        return edits, counts, links
    dcol = db_cols[END_HEADER]
    by_start: dict[tuple[str, int], list[dict]] = {}
    for s in songs:
        if s["start"] is not None:
            by_start.setdefault((s["date"], s["start"]), []).append(s)
    d: dict[str, str] = {}
    dn = 0
    for r in db_rows:
        c = r["cells"]
        start_text = c.get("動画内の時間", "").strip()
        start = parse_time(start_text)
        if start is None:
            continue
        cands = by_start.get((c.get("配信日", "").strip(), start), [])
        same = [s for s in cands if _norm_title(s["title"]) == _norm_title(c.get("曲名", ""))]
        match = same[0] if same else (cands[0] if len(cands) == 1 else None)
        if not match:
            continue
        st = starts.get(match["key"])
        if st is not None and "動画内の時間" in db_cols:
            d[f"{db_cols['動画内の時間']}{r['row']}"] = format_time(st, start_text)
            new = _with_time(next(iter(r["links"].values()), None), st)
            if new:
                for name in ("その場面へ", "リンク"):
                    if name in db_cols and name in r["links"]:
                        links.setdefault(SHEET_DB, {})[f"{db_cols[name]}{r['row']}"] = new
        if match["key"] not in ends:
            continue
        end = ends[match["key"]]
        d[f"{dcol}{r['row']}"] = format_time(end, start_text) if end is not None else ""
        if end is not None:
            dn += 1
    if d:
        edits[SHEET_DB] = d
        counts["「ドラゴンボールの曲」シートの終了時間"] = dn
    return edits, counts, links


# ------------------------------------------------------------------ 手元の動画ファイルとの対応

VIDEO_EXTS = (".mp4", ".m4v", ".mov", ".webm", ".mkv", ".mp3", ".m4a", ".aac", ".wav", ".ogg", ".opus", ".flac")


def _date_forms(date: str) -> list[str]:
    """'2019/02/10' → ファイル名に入っていそうな書き方（20190210・2019-02-10 など）"""
    m = re.match(r"^(\d{4})\D(\d{1,2})\D(\d{1,2})$", date or "")
    if not m:
        return []
    y, mo, d = m.group(1), m.group(2).zfill(2), m.group(3).zfill(2)
    return [f"{y}{mo}{d}", f"{y}-{mo}-{d}", f"{y}_{mo}_{d}", f"{y}.{mo}.{d}", f"{y}年{int(mo)}月{int(d)}日"]


_V_DATE = re.compile(r"^(\d{4})\D(\d{1,2})\D(\d{1,2})(?:\s*[-~〜]\s*(\d{1,2}))?")
_V_PART = re.compile(r"[（(]\s*(\d+)\s*[/_／]\s*(\d+)\s*[）)]")
_F_DATE = re.compile(r"(?<!\d)(\d{4})[-_.年/]?(\d{1,2})[-_.月/]?(\d{1,2})(?:日)?(?:\s*[-~〜]\s*(\d{1,2}))?")


def _files_for_date(date: str, files: list[str]) -> list[str]:
    """配信日（'2022/08/16-17'・'2018/07/14（1/5）' など）に合うファイル。
    ファイル名の日付は 2022_08_16-17・20220816 など。分割した配信は「1_5」のような番号も合わせる。
    名前が途中で切れて日が 1 けたになっているもの（2018_07_1）も、その日の候補にする"""
    m = _V_DATE.match(date or "")
    if not m:
        return []
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    part = _V_PART.search(date)
    exact, loose = [], []
    for f in files:
        name = os.path.basename(f)
        fm = _F_DATE.search(name)
        if not fm or int(fm.group(1)) != y or int(fm.group(2)) != mo:
            continue
        if part:
            n, t = part.groups()
            if not re.search(rf"(?<!\d){n}\s*[_/／of ]+\s*{t}(?!\d)", name[fm.end():]):
                continue
        fd = fm.group(3)
        if int(fd) == d:
            exact.append(f)
        elif str(d).startswith(fd) and len(fd) < len(str(d)):
            loose.append(f)
    return exact or loose


def match_video_files(videos: list[dict], files: list[str], manual: dict | None = None) -> dict[str, str]:
    """
    動画（Excel の「使う動画」）ごとに、手元の動画ファイルを決める。{動画の key: ファイル名}
    1. 画面で選んだもの（manual。None は「使わない」）
    2. ファイル名に動画の ID（YouTube の 11 文字・sm〜）が入っているもの（yt-dlp などで保存した名前）
    3. ファイル名に配信日が入っていて、その日の動画も、その日付のファイルも 1 つだけのとき
    """
    manual = manual or {}
    out: dict[str, str] = {}
    used: set[str] = set(v for v in manual.values() if v)
    for v in videos:
        key = v["key"]
        if key in manual:
            if manual[key] in files:
                out[key] = manual[key]
            continue
        vid = v.get("id") or ""
        if not vid:
            continue
        if v.get("kind") == "youtube":
            pat = re.compile(r"(?<![A-Za-z0-9_-])" + re.escape(vid) + r"(?![A-Za-z0-9_-])")
        else:
            pat = re.compile(r"(?<![A-Za-z0-9])" + re.escape(vid) + r"(?!\d)")
        hits = [f for f in files if pat.search(os.path.basename(f)) and f not in used]
        if hits:
            out[key] = sorted(hits)[0]
            used.add(out[key])
    for v in videos:
        if v["key"] in out or v["key"] in manual:
            continue
        hits = _files_for_date(v.get("date") or "", [f for f in files if f not in used])
        if len(hits) == 1 and sum(1 for w in videos if w["key"] not in out and _files_for_date(w.get("date") or "", hits)) == 1:
            out[v["key"]] = hits[0]
            used.add(hits[0])
    return out
