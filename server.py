"""
曲の終了時間を記録するアプリのサーバー（Python の標準機能だけで動く）。

  python3 server.py            … 起動してブラウザを開く
  python3 server.py --no-browser

- 起動するとまず git pull で最新版を取り込み、更新があれば新しい版で起動し直す（オフライン・失敗時は今の版のまま）。
- 記録（曲の開始時間・終了時間）はこのフォルダの progress.json に自動で保存する。
- Excel（.xlsx）はこのフォルダに置く（画面から選んで取り込むこともできる）。書き出しは「元の名前_終了時間入り.xlsx」。
- 動画ファイルは videos フォルダに入れると、Excel の動画に自動で結びつけて画面で再生できる（どの動画か画面で選び直すこともできる）。
- 127.0.0.1（この PC の中）からだけ使える。
"""
from __future__ import annotations

import json
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import unquote, urlparse

APP_DIR = os.path.dirname(os.path.abspath(__file__))
PROGRESS_FILE = os.path.join(APP_DIR, "progress.json")
STATIC = {"/": ("index.html", "text/html; charset=utf-8"), "/app.js": ("app.js", "text/javascript; charset=utf-8"), "/style.css": ("style.css", "text/css; charset=utf-8")}
PORT = 8768
EXPORT_SUFFIX = "_終了時間入り"
MAX_UPLOAD = 50 * 1024 * 1024
VIDEO_DIR = os.path.join(APP_DIR, "videos")


# ------------------------------------------------------------------ 起動時の更新（git pull）


def self_update() -> None:
    """最新版を取り込む。更新があれば、新しい版の server.py で起動し直す"""
    if os.environ.get("SONG_ENDTIME_UPDATED") == "1":
        return
    if not os.path.isdir(os.path.join(APP_DIR, ".git")) or shutil.which("git") is None:
        return

    def git(*args: str) -> str:
        r = subprocess.run(["git", *args], cwd=APP_DIR, capture_output=True, text=True, timeout=30)
        if r.returncode != 0:
            raise RuntimeError(r.stderr.strip())
        return r.stdout.strip()

    try:
        before = git("rev-parse", "HEAD")
        print("最新版を確認しています…")
        git("pull", "--ff-only")
        after = git("rev-parse", "HEAD")
    except Exception as e:  # オフライン・認証なし・手で変更したファイルがある など
        print(f"最新版を取り込めなかったので、今の版で起動します（{str(e).splitlines()[0] if str(e) else 'エラー'}）")
        return
    if before == after:
        print("最新版です。")
        return
    print("新しい版を取り込みました。起動し直します…")
    env = dict(os.environ, SONG_ENDTIME_UPDATED="1")
    # 起動ファイルや server.py 自体が書きかわっていても大丈夫なように、新しい server.py を別のプロセスで起動する
    sys.exit(subprocess.call([sys.executable, os.path.join(APP_DIR, "server.py"), *sys.argv[1:]], env=env))


# 更新は、ほかのモジュールを読み込む前に行う（読み込んだ後に書きかわると古い版と混ざるため）
if __name__ == "__main__":
    self_update()

import songs  # noqa: E402
import xlsxio  # noqa: E402

# ------------------------------------------------------------------ 記録（progress.json）

lock = threading.Lock()


def load_progress() -> dict:
    try:
        with open(PROGRESS_FILE, encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            raise ValueError
    except FileNotFoundError:
        data = {}
    except (ValueError, OSError):
        # 壊れていたら残しておき、新しく始める
        bad = PROGRESS_FILE + f".broken-{int(time.time())}"
        try:
            os.replace(PROGRESS_FILE, bad)
            print(f"progress.json が読めなかったので {os.path.basename(bad)} に名前を変えて残しました")
        except OSError:
            pass
        data = {}
    for field in ("ends", "starts"):
        d = data.get(field)
        data[field] = {str(k): (songs.tenths(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None) for k, v in (d.items() if isinstance(d, dict) else [])}
    data.setdefault("source", None)
    lv = data.get("localVideos")
    # 動画の key → videos フォルダのファイル名（None は「手元のファイルを使わない」）
    data["localVideos"] = {str(k): (v if isinstance(v, str) else None) for k, v in (lv.items() if isinstance(lv, dict) else [])}
    return data


def save_progress(data: dict) -> None:
    data["version"] = 1
    data["updatedAt"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    tmp = PROGRESS_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, PROGRESS_FILE)  # 途中で止まっても壊れないように、書き終えてから置きかえる


progress = load_progress()
# 読み込んだ Excel（ファイル名 → (更新時刻, 曲の一覧)）
cache: dict[str, tuple[float, dict]] = {}


def xlsx_files() -> list[str]:
    names = [n for n in os.listdir(APP_DIR) if n.lower().endswith(".xlsx") and not n.startswith("~$")]
    return sorted(names, key=lambda n: os.path.getmtime(os.path.join(APP_DIR, n)), reverse=True)


def video_files() -> list[str]:
    """videos フォルダ（とその下 1 段のフォルダ）の動画・音声ファイル。名前は / 区切り"""
    out: list[str] = []
    try:
        top = sorted(os.listdir(VIDEO_DIR))
    except OSError:
        return out
    for n in top:
        if n.startswith("."):
            continue
        full = os.path.join(VIDEO_DIR, n)
        if os.path.isdir(full):
            try:
                out += [f"{n}/{m}" for m in sorted(os.listdir(full)) if not m.startswith(".") and m.lower().endswith(songs.VIDEO_EXTS)]
            except OSError:
                pass
        elif n.lower().endswith(songs.VIDEO_EXTS):
            out.append(n)
    return out


def open_folder(path: str) -> None:
    os.makedirs(path, exist_ok=True)
    if sys.platform == "darwin":
        subprocess.Popen(["open", path])
    elif os.name == "nt":
        os.startfile(path)  # type: ignore[attr-defined]  # Windows だけにある
    else:
        subprocess.Popen(["xdg-open", path])


def safe_name(name: str) -> str | None:
    """このフォルダの中の .xlsx のファイル名だけを受け付ける"""
    base = os.path.basename(name.replace("\\", "/"))
    if base != name or not base.lower().endswith(".xlsx") or base.startswith("."):
        return None
    return base


def current_source() -> str | None:
    files = xlsx_files()
    src = progress.get("source")
    if src in files:
        return src
    # 書き出したファイル以外で、一番新しいもの
    plain = [n for n in files if EXPORT_SUFFIX not in n]
    return (plain or files or [None])[0]


def songs_of(name: str) -> dict:
    path = os.path.join(APP_DIR, name)
    mtime = os.path.getmtime(path)
    hit = cache.get(name)
    if hit and hit[0] == mtime:
        return hit[1]
    data = songs.load_songs(path)
    cache[name] = (mtime, data)
    return data


def state() -> dict:
    src = current_source()
    files = video_files()
    out: dict = {"files": xlsx_files(), "source": src, "songs": [], "videos": [], "ends": {}, "starts": {}, "error": None, "hasEndColumn": False, "videoFiles": files, "localVideos": {}, "videoFolder": VIDEO_DIR}
    if not src:
        return out
    try:
        data = songs_of(src)
    except (xlsxio.XlsxError, OSError, KeyError, ValueError) as e:
        out["error"] = f"「{src}」を読み込めませんでした：{e}"
        return out
    # Excel の時間と記録を合わせる（ほかで直した Excel の時間が、古い記録で上書きされないように）
    before = json.dumps([progress["ends"], progress["starts"], progress.get("excel")], sort_keys=True, ensure_ascii=False)
    synced = songs.sync_with_excel(progress, src, os.path.getmtime(os.path.join(APP_DIR, src)), data)
    after = json.dumps([progress["ends"], progress["starts"], progress.get("excel")], sort_keys=True, ensure_ascii=False)
    if before != after or progress.get("source") != src:
        progress["source"] = src
        save_progress(progress)
    out.update({"songs": data["songs"], "videos": data["videos"], "ends": dict(progress["ends"]), "starts": dict(progress["starts"]), "hasEndColumn": data["hasEndColumn"], "synced": synced})
    out["localVideos"] = songs.match_video_files(data["videos"], files, progress["localVideos"])
    return out


# ------------------------------------------------------------------ HTTP


class Handler(BaseHTTPRequestHandler):
    server_version = "song_endtime"

    def log_message(self, fmt: str, *args) -> None:  # 画面を流れる記録を出さない
        pass

    def send_json(self, obj: object, status: int = 200) -> None:
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def error_json(self, msg: str, status: int = 400) -> None:
        self.send_json({"error": msg}, status)

    def read_body(self, limit: int) -> bytes:
        n = int(self.headers.get("Content-Length") or 0)
        if n < 0 or n > limit:
            raise ValueError("大きすぎます")
        return self.rfile.read(n)

    def read_json(self) -> dict:
        data = json.loads(self.read_body(1024 * 1024).decode("utf-8") or "{}")
        if not isinstance(data, dict):
            raise ValueError("形式が正しくありません")
        return data

    def same_origin(self) -> bool:
        # ほかのサイトからこのサーバーを操作されないように、書きかえる操作は同じ画面からだけ受け付ける
        origin = self.headers.get("Origin")
        host = self.headers.get("Host", "")
        return origin is None or urlparse(origin).netloc == host

    def do_GET(self) -> None:
        path = urlparse(self.path).path
        if path in STATIC:
            name, ctype = STATIC[path]
            try:
                with open(os.path.join(APP_DIR, name), "rb") as f:
                    body = f.read()
            except OSError:
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)
            return
        if path.startswith("/video/"):
            self.send_video(unquote(path[len("/video/"):]))
            return
        if path == "/api/state":
            with lock:
                self.send_json(state())
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def send_video(self, name: str) -> None:
        """videos フォルダの動画を送る。途中から読む（Range）に対応して、好きな位置へ飛べるようにする"""
        if name not in video_files():  # 一覧にあるファイルだけ（フォルダの外は読めない）
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        full = os.path.join(VIDEO_DIR, *name.split("/"))
        try:
            size = os.path.getsize(full)
            f = open(full, "rb")
        except OSError:
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        with f:
            start, end, status = 0, size - 1, 200
            m = re.match(r"^bytes=(\d*)-(\d*)$", (self.headers.get("Range") or "").strip())
            if m and (m.group(1) or m.group(2)):
                if m.group(1):
                    start = int(m.group(1))
                    end = min(int(m.group(2)), size - 1) if m.group(2) else size - 1
                else:
                    start = max(0, size - int(m.group(2)))
                if start > end or start >= size:
                    self.send_response(HTTPStatus.REQUESTED_RANGE_NOT_SATISFIABLE)
                    self.send_header("Content-Range", f"bytes */{size}")
                    self.end_headers()
                    return
                status = 206
            ext = os.path.splitext(name)[1].lower()
            ctype = {".mkv": "video/x-matroska", ".opus": "audio/ogg", ".m4a": "audio/mp4", ".m4v": "video/mp4"}.get(ext) or mimetypes.guess_type(name)[0] or "application/octet-stream"
            self.send_response(status)
            self.send_header("Content-Type", ctype)
            self.send_header("Accept-Ranges", "bytes")
            self.send_header("Content-Length", str(end - start + 1))
            if status == 206:
                self.send_header("Content-Range", f"bytes {start}-{end}/{size}")
            self.end_headers()
            f.seek(start)
            left = end - start + 1
            try:
                while left > 0:
                    chunk = f.read(min(1024 * 1024, left))
                    if not chunk:
                        break
                    self.wfile.write(chunk)
                    left -= len(chunk)
            except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
                pass  # 別の位置へ飛んだときなど、ブラウザが途中で読むのをやめた

    def do_POST(self) -> None:
        if not self.same_origin():
            self.error_json("この操作はアプリの画面からだけできます", 403)
            return
        path = urlparse(self.path).path
        try:
            if path == "/api/time":
                self.post_time()
            elif path == "/api/source":
                self.post_source()
            elif path == "/api/upload":
                self.post_upload()
            elif path == "/api/export":
                self.post_export()
            elif path == "/api/localvideo":
                self.post_localvideo()
            elif path == "/api/openfolder":
                open_folder(VIDEO_DIR)
                self.send_json({"ok": True})
            else:
                self.send_error(HTTPStatus.NOT_FOUND)
        except (ValueError, json.JSONDecodeError) as e:
            self.error_json(f"送られた内容が正しくありません：{e}")
        except xlsxio.XlsxError as e:
            self.error_json(str(e))
        except OSError as e:
            self.error_json(f"ファイルを読み書きできませんでした：{e}", 500)

    def post_time(self) -> None:
        """1 曲の開始時間（field=start）か終了時間（field=end）を記録する。seconds が null なら記録を消す"""
        data = self.read_json()
        key = data.get("key")
        sec = data.get("seconds")
        field = {"start": "starts", "end": "ends"}.get(str(data.get("field", "end")))
        if not field:
            raise ValueError("start か end を指定してください")
        if not isinstance(key, str) or not key or len(key) > 1000:
            raise ValueError("曲の指定がありません")
        if sec is not None and (not isinstance(sec, (int, float)) or sec < 0 or sec > 24 * 3600):
            raise ValueError("時間が正しくありません")
        with lock:
            if data.get("remove"):
                progress[field].pop(key, None)  # 記録そのものをやめる（Excel のまま。書き出しで触らない）
            else:
                progress[field][key] = None if sec is None else songs.tenths(sec)
            save_progress(progress)
        self.send_json({"ok": True})

    def post_localvideo(self) -> None:
        """動画に使う手元のファイルを選ぶ。name が null なら「使わない」、auto が true なら自動に戻す"""
        data = self.read_json()
        key = data.get("key")
        name = data.get("name")
        if not isinstance(key, str) or not key or len(key) > 1000:
            raise ValueError("動画の指定がありません")
        with lock:
            if data.get("auto"):
                progress["localVideos"].pop(key, None)
            else:
                if name is not None and name not in video_files():
                    raise ValueError("そのファイルは videos フォルダにありません")
                progress["localVideos"][key] = name
            save_progress(progress)
            self.send_json(state())

    def post_source(self) -> None:
        name = safe_name(str(self.read_json().get("name", "")))
        if not name or name not in xlsx_files():
            raise ValueError("そのファイルはありません")
        with lock:
            progress["source"] = name
            save_progress(progress)
            self.send_json(state())

    def post_upload(self) -> None:
        q = urlparse(self.path).query
        name = safe_name(unquote(q.split("name=", 1)[1]) if "name=" in q else "")
        if not name:
            raise ValueError("Excel ファイル（.xlsx）を選んでください")
        body = self.read_body(MAX_UPLOAD)
        tmp = os.path.join(APP_DIR, ".upload.tmp")
        with open(tmp, "wb") as f:
            f.write(body)
        try:
            songs.load_songs(tmp)  # 読めるか先に確かめる
        except Exception:
            os.remove(tmp)
            raise
        dst = os.path.join(APP_DIR, name)
        if os.path.exists(dst):
            # 同じ名前があれば、前のものは残しておく
            stem = name[:-5]
            os.replace(dst, os.path.join(APP_DIR, f"{stem}_前のもの_{time.strftime('%Y%m%d-%H%M%S')}.xlsx"))
        os.replace(tmp, dst)
        with lock:
            cache.pop(name, None)
            progress["source"] = name
            save_progress(progress)
            self.send_json(state())

    def post_export(self) -> None:
        with lock:
            src = current_source()
            if not src:
                raise ValueError("Excel ファイルがありません")
            data = songs_of(src)
            path = os.path.join(APP_DIR, src)
            edits, counts, links = songs.export_edits(path, data["songs"], progress["ends"], progress["starts"])
            stem = src[:-5]
            if stem.endswith(EXPORT_SUFFIX):
                stem = stem[: -len(EXPORT_SUFFIX)]
            out_name = f"{stem}{EXPORT_SUFFIX}.xlsx"
            out_path = os.path.join(APP_DIR, out_name)
            tmp = out_path + ".tmp"
            xlsxio.write_cells(path, tmp, edits, links)
            try:
                os.replace(tmp, out_path)
            except PermissionError:
                os.remove(tmp)
                raise ValueError(f"「{out_name}」を Excel で開いたままだと書き出せません。閉じてからもう一度押してください")
            songs.mark_exported(progress)
            save_progress(progress)
        self.send_json({"ok": True, "file": out_name, "folder": APP_DIR, "counts": counts})


def main() -> None:
    no_browser = "--no-browser" in sys.argv
    httpd = None
    port = PORT
    for p in range(PORT, PORT + 10):
        try:
            httpd = ThreadingHTTPServer(("127.0.0.1", p), Handler)
            port = p
            break
        except OSError:
            continue
    if httpd is None:
        print("使えるポートがありませんでした。ほかで起動していないか確かめてください。")
        sys.exit(1)
    os.makedirs(VIDEO_DIR, exist_ok=True)
    url = f"http://127.0.0.1:{port}/"
    print(f"起動しました：{url}")
    print("終わるときは、この画面で Ctrl+C を押すか、画面を閉じてください。")
    if not no_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n終了しました。")


if __name__ == "__main__":
    main()
