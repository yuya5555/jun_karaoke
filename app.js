// 曲の終了時間メモ：画面の動き
'use strict';

const $ = (id) => document.getElementById(id);

const app = {
  files: [],
  source: null,
  songs: [],
  videos: [],
  ends: {},
  /** アプリで記録した開始時間（Excel の開始時間より優先） */
  starts: {},
  hasEndColumn: true,
  videoKey: null,
  selected: null,
  /** 1 つ前に戻す用：{ key, field, prev } */
  undo: [],
  /** 動画ごとに「ほかの場所から選ぶ」で選んだファイル（Object URL。この画面を開いている間だけ） */
  localFiles: new Map(),
  /** videos フォルダのファイル */
  videoFiles: [],
  /** 動画の key → videos フォルダのファイル名（自動で決めたもの・選んだもの） */
  localVideos: {},
  /** いま再生しているもの（変わったときだけプレーヤーを開き直す） */
  playing: '',
};

// ------------------------------------------------------------------ 時間

/** 0.1 秒単位に丸める（記録する時間はすべてこれを通す） */
function tenths(sec) {
  return Math.max(0, Math.round(sec * 10) / 10);
}

/** 秒 → '0:04:27'。0.1 秒があれば '0:04:27.3' */
function fmt(sec) {
  if (sec === null || sec === undefined || !Number.isFinite(sec)) return '';
  const d = Math.round(Math.max(0, sec) * 10);
  const whole = Math.floor(d / 10);
  const h = Math.floor(whole / 3600);
  const m = Math.floor((whole % 3600) / 60);
  const s = whole % 60;
  return `${h}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}${d % 10 ? `.${d % 10}` : ''}`;
}

/** 0.1 秒まで（今の時間の表示用） */
function fmtFine(sec) {
  if (!Number.isFinite(sec)) return '';
  const d = Math.floor(Math.max(0, sec) * 10 + 1e-6);
  return `${fmt(Math.floor(d / 10))}.${d % 10}`;
}

function fmtLen(sec) {
  if (!Number.isFinite(sec) || sec < 0) return '';
  const m = Math.floor(sec / 60);
  const d = Math.round((sec % 60) * 10);
  return `${m}:${String(Math.floor(d / 10)).padStart(2, '0')}${d % 10 ? `.${d % 10}` : ''}`;
}

/** '4:27' / '1:23:45' / '83' / '4:27.3' → 秒。空なら null、読めなければ NaN */
function parseTime(text) {
  const s = String(text ?? '')
    .normalize('NFKC')
    .trim();
  if (!s) return null;
  if (/^\d+(\.\d+)?$/.test(s)) return tenths(Number(s));
  const m = /^(?:(\d+):)?(\d{1,2}):(\d{1,2})(\.\d+)?$/.exec(s);
  if (!m) return NaN;
  const h = Number(m[1] ?? 0);
  const mi = Number(m[2]);
  const se = Number(m[3]);
  if (se >= 60 || (m[1] !== undefined && mi >= 60)) return NaN;
  return tenths(h * 3600 + mi * 60 + se + Number(m[4] ?? 0));
}

// ------------------------------------------------------------------ サーバーとのやりとり

async function api(path, body, raw) {
  const opt = body === undefined ? {} : { method: 'POST', body: raw ? body : JSON.stringify(body), headers: raw ? {} : { 'Content-Type': 'application/json' } };
  const res = await fetch(path, opt);
  let data = null;
  try {
    data = await res.json();
  } catch {
    // 中身が JSON でない（サーバーが止まっているなど）
  }
  if (!res.ok || !data) throw new Error((data && data.error) || `サーバーとやりとりできませんでした（${res.status}）`);
  return data;
}

function showMessage(text, kind = 'warn') {
  const el = $('message');
  if (!text) {
    el.hidden = true;
    return;
  }
  el.hidden = false;
  el.className = kind;
  el.textContent = text;
}

function applyState(st) {
  app.files = st.files;
  app.source = st.source;
  app.songs = st.songs;
  app.videos = st.videos;
  app.ends = st.ends || {};
  app.starts = st.starts || {};
  app.hasEndColumn = st.hasEndColumn;
  app.videoFiles = st.videoFiles || [];
  app.localVideos = st.localVideos || {};
  if (st.error) showMessage(st.error, 'error');
  else if (!st.source) showMessage('「取り込んだExcel」フォルダに Excel ファイル（.xlsx）がありません。上の「別の Excel を取り込む」から選んでください。');
  else if (!st.hasEndColumn) showMessage('この Excel の「全曲タイムテーブル」シートに「終了時間」の列がありません。記録はできますが、Excel に書き出すには「終了時間」という見出しの列が必要です。');
  else if (st.synced) showMessage(`Excel で直されていた ${st.synced} 曲の時間を取り込みました（アプリの古い記録より Excel を優先しました）。`, 'ok');
  else showMessage(null);
  renderSources();
  const keep = app.videos.some((v) => v.key === app.videoKey) ? app.videoKey : loadPref('video');
  selectVideo(app.videos.some((v) => v.key === keep) ? keep : app.videos[0]?.key ?? null, { keepSelection: true });
  // 動画ファイルを入れた・選び直したなどで、再生するものが変わったら開き直す（今の位置のまま）
  const v = currentVideo();
  if (v && app.playing && playSourceOf(v) !== app.playing) openPlayerFor(v, player.usable() ? player.time() : selectedStart());
}

function selectedStart() {
  const list = videoSongs();
  const i = list.findIndex((s) => s.key === app.selected);
  return i >= 0 ? startOf(list, i) : 0;
}

async function refresh() {
  try {
    applyState(await api('/api/state'));
  } catch (e) {
    showMessage(String(e.message || e), 'error');
  }
}

let saveTimer = 0;
async function saveTime(key, field, seconds) {
  try {
    // seconds が undefined のときは「記録をやめる」（Excel の時間のまま。書き出しで触らない）
    await api('/api/time', seconds === undefined ? { key, field, seconds: null, remove: true } : { key, field, seconds });
    $('saved').textContent = `保存しました ${new Date().toLocaleTimeString()}`;
  } catch (e) {
    $('saved').textContent = '';
    showMessage(`保存できませんでした：${e.message}\nアプリ（server.py）が動いているか確かめてください。`, 'error');
  }
  clearTimeout(saveTimer);
}

// ------------------------------------------------------------------ 好みの記憶（この PC のブラウザだけ）

function loadPref(name) {
  try {
    return localStorage.getItem(`jun_karaoke.${name}`);
  } catch {
    return null;
  }
}
function savePref(name, value) {
  try {
    if (value === null || value === undefined) localStorage.removeItem(`jun_karaoke.${name}`);
    else localStorage.setItem(`jun_karaoke.${name}`, value);
  } catch {
    // 保存できなくても動く
  }
}

// ------------------------------------------------------------------ 再生（YouTube / 手元のファイル）

const player = {
  mode: 'none', // 'youtube' | 'local' | 'none'
  yt: null,
  ytReady: false,
  ytLoading: null,
  pendingYt: null,
  /** 開くたびに増やす（遅れて届いた YouTube の結果で、今のプレーヤーを上書きしないため） */
  openToken: 0,
  time() {
    if (this.mode === 'local') return $('local').currentTime;
    if (this.mode === 'youtube' && this.ytReady && this.yt?.getCurrentTime) return this.yt.getCurrentTime() || 0;
    return 0;
  },
  seek(t) {
    t = Math.max(0, t);
    if (this.mode === 'local') $('local').currentTime = t;
    else if (this.mode === 'youtube' && this.ytReady) this.yt.seekTo(t, true);
  },
  play() {
    if (this.mode === 'local') $('local').play().catch(() => {});
    else if (this.mode === 'youtube' && this.ytReady) this.yt.playVideo();
  },
  playing() {
    if (this.mode === 'local') return !$('local').paused;
    if (this.mode === 'youtube' && this.ytReady) return this.yt.getPlayerState() === 1;
    return false;
  },
  toggle() {
    if (this.playing()) {
      if (this.mode === 'local') $('local').pause();
      else if (this.mode === 'youtube' && this.ytReady) this.yt.pauseVideo();
    } else this.play();
  },
  rate(r) {
    if (this.mode === 'local') $('local').playbackRate = r;
    else if (this.mode === 'youtube' && this.ytReady) this.yt.setPlaybackRate(r);
  },
  usable() {
    return this.mode === 'local' || (this.mode === 'youtube' && this.ytReady);
  },
};

function loadYouTubeApi() {
  if (player.ytLoading) return player.ytLoading;
  player.ytLoading = new Promise((resolve, reject) => {
    window.onYouTubeIframeAPIReady = () => resolve();
    const s = document.createElement('script');
    s.src = 'https://www.youtube.com/iframe_api';
    s.onerror = () => reject(new Error('YouTube につながりませんでした'));
    document.head.appendChild(s);
  });
  return player.ytLoading;
}

function showNoPlayer(text) {
  $('noPlayer').hidden = !text;
  $('noPlayer').textContent = text || '';
}

async function openYouTube(id, start) {
  player.mode = 'youtube';
  $('local').hidden = true;
  $('local').pause();
  $('ytHost').hidden = false;
  showNoPlayer('');
  const token = ++player.openToken;
  try {
    await loadYouTubeApi();
  } catch (e) {
    if (token !== player.openToken) return; // 待っている間に別の動画・ファイルに切りかえた
    player.mode = 'none';
    showNoPlayer(`${e.message}。\nインターネットにつながっているか確かめてください。\n保存した動画ファイルを videos フォルダに入れれば、それで再生できます。`);
    return;
  }
  if (token !== player.openToken) return;
  if (!player.yt) {
    player.ytReady = false;
    player.yt = new YT.Player('yt', {
      videoId: id,
      playerVars: { start: Math.floor(start || 0), rel: 0, playsinline: 1, origin: location.origin },
      events: {
        onReady: () => {
          player.ytReady = true;
          player.rate(Number($('rate').value));
        },
        onError: (e) => {
          const why =
            e.data === 101 || e.data === 150 || e.data === 153
              ? 'この動画は、ほかのページの中での再生が許可されていません。'
              : e.data === 100
                ? 'この動画は見つかりません（削除・非公開の可能性）。'
                : `YouTube の再生でエラーが起きました（${e.data}）。`;
          showNoPlayer(`${why}\n「別のタブで開く」で見ながら終了時間を手で入力するか、\n保存した動画ファイルを videos フォルダに入れてください。`);
        },
      },
    });
  } else if (player.ytReady) {
    player.yt.cueVideoById({ videoId: id, startSeconds: Math.floor(start || 0) });
  }
}

function openLocal(url) {
  player.openToken++;
  player.mode = 'local';
  if (player.ytReady) player.yt.pauseVideo();
  $('ytHost').hidden = true;
  showNoPlayer('');
  const v = $('local');
  v.hidden = false;
  if (v.src !== new URL(url, location.href).href) v.src = url;
  v.playbackRate = Number($('rate').value);
}

function openNone(text) {
  player.openToken++;
  player.mode = 'none';
  if (player.ytReady) player.yt.pauseVideo();
  $('local').pause();
  $('local').hidden = true;
  $('ytHost').hidden = true;
  showNoPlayer(text);
}

function currentVideo() {
  return app.videos.find((v) => v.key === app.videoKey) || null;
}

/** その動画をどれで再生するか：ほかの場所から選んだファイル → videos フォルダのファイル → YouTube */
function playSourceOf(video) {
  const picked = app.localFiles.get(video.key);
  if (picked) return `pick:${picked.url}`;
  const file = app.localVideos[video.key];
  if (file) return `file:${file}`;
  return video.kind;
}

function openPlayerFor(video, start) {
  app.playing = playSourceOf(video);
  renderVideoFile();
  const picked = app.localFiles.get(video.key);
  const file = app.localVideos[video.key];
  const local = picked || (file ? { url: `/video/${file.split('/').map(encodeURIComponent).join('/')}`, name: file } : null);
  if (local) {
    openLocal(local.url);
    $('playerNote').textContent = picked ? `ほかの場所のファイル：${local.name}（この画面を閉じると選び直しが必要）` : '';
    const v = $('local');
    const go = () => player.seek(start || 0);
    if (v.readyState >= 1) go();
    else v.addEventListener('loadedmetadata', go, { once: true });
    return;
  }
  $('playerNote').textContent = '';
  if (video.kind === 'youtube') openYouTube(video.id, start);
  else
    openNone(
      `${video.kind === 'niconico' ? 'ニコニコ動画' : 'この動画'}はこの画面の中では再生できません。\n` +
        '保存した動画ファイルを videos フォルダに入れて、下の一覧から選んでください。\n' +
        '（ファイル名に動画の番号「' + (video.id || '') + '」か配信日が入っていれば、自動で選ばれます）',
    );
}

/** 「再生する手元のファイル」の一覧 */
function renderVideoFile() {
  const sel = $('videoFile');
  const v = currentVideo();
  sel.innerHTML = '';
  const add = (value, text) => {
    const o = document.createElement('option');
    o.value = value;
    o.textContent = text;
    sel.appendChild(o);
  };
  add('', app.videoFiles.length ? '手元の動画ファイル：使わない' : '手元の動画ファイル：videos フォルダにありません');
  for (const f of app.videoFiles) add(f, `🎞 ${f}`);
  const picked = v && app.localFiles.get(v.key);
  if (picked) add('__picked', `🎞 ${picked.name}（ほかの場所）`);
  sel.value = picked ? '__picked' : (v && app.localVideos[v.key]) || '';
  sel.disabled = !v;
}

// ------------------------------------------------------------------ 曲の一覧

function videoSongs() {
  return app.songs.filter((s) => s.video === app.videoKey);
}

function endOf(s) {
  const v = app.ends[s.key];
  return v === undefined ? null : v;
}

/** その曲の開始時間：アプリで記録したもの、無ければ Excel のもの（どちらも無ければ null） */
function ownStart(s) {
  const v = app.starts[s.key];
  return v === undefined || v === null ? s.start : v;
}

/** 曲の始まり（開始時間が「不明」の曲は、前の曲の終了時間か開始時間） */
function startOf(list, i) {
  for (let j = i; j >= 0; j--) {
    if (j < i && endOf(list[j]) !== null) return endOf(list[j]);
    if (ownStart(list[j]) !== null) return ownStart(list[j]);
  }
  return null;
}

/** 次の曲（開始時間が分かっているもの）の開始時間 */
function nextStartOf(list, i) {
  const s0 = startOf(list, i) ?? -1;
  for (let j = i + 1; j < list.length; j++) {
    const st = ownStart(list[j]);
    if (st !== null && st > s0) return st;
  }
  return null;
}

function checkOf(list, i) {
  const end = endOf(list[i]);
  if (end === null) return null;
  const start = startOf(list, i);
  if (start !== null && end <= start) return { kind: 'bad', text: '開始より前です' };
  const next = nextStartOf(list, i);
  if (next !== null && end > next) return { kind: 'warn', text: `次の曲の開始（${fmt(next)}）より後です` };
  return null;
}

function renderSources() {
  const sel = $('source');
  sel.innerHTML = '';
  // フォルダごとにまとめて表示する（取り込んだもの → 書き出したもの → その他）
  const groups = [['取り込んだExcel/', '取り込んだExcel'], ['書き出したExcel/', '書き出したExcel'], ['', 'その他']];
  for (const [prefix, label] of groups) {
    const list = app.files.filter((f) => (prefix ? f.startsWith(prefix) : !groups.some(([p]) => p && f.startsWith(p))));
    if (!list.length) continue;
    const g = document.createElement('optgroup');
    g.label = label;
    for (const f of list) {
      const o = document.createElement('option');
      o.value = f;
      o.textContent = f.slice(prefix.length);
      g.appendChild(o);
    }
    sel.appendChild(g);
  }
  sel.value = app.source || '';
  sel.disabled = app.files.length === 0;
  $('export').disabled = !app.source;
}

function renderVideoList() {
  const sel = $('videoList');
  sel.innerHTML = '';
  for (const v of app.videos) {
    const list = app.songs.filter((s) => s.video === v.key);
    const done = list.filter((s) => endOf(s) !== null).length;
    const o = document.createElement('option');
    o.value = v.key;
    const site = v.kind === 'youtube' ? '' : v.kind === 'niconico' ? '［ニコニコ］' : '［その他］';
    const file = app.localVideos[v.key] || app.localFiles.has(v.key) ? '🎞 ' : '';
    o.textContent = `${file}${v.date}　${site}${v.title || ''}　（${done} / ${list.length}）`;
    sel.appendChild(o);
  }
  sel.value = app.videoKey || '';
  const all = app.songs.length;
  const done = app.songs.filter((s) => endOf(s) !== null).length;
  $('total').textContent = all ? `全体 ${done} / ${all} 曲` : '';
}

function renderSongs() {
  const list = videoSongs();
  const tbody = document.querySelector('#songs tbody');
  tbody.innerHTML = '';
  list.forEach((s, i) => {
    const tr = document.createElement('tr');
    tr.dataset.key = s.key;
    const end = endOf(s);
    if (end !== null) tr.classList.add('done');
    if (s.key === app.selected) tr.classList.add('selected');
    if (/^【/.test(s.title)) tr.classList.add('marker');
    const start = startOf(list, i);
    const check = checkOf(list, i);
    tr.innerHTML = `
      <td class="num">${i + 1}</td>
      <td class="start"><input type="text" inputmode="numeric" aria-label="開始時間" /></td>
      <td class="title"></td>
      <td class="end"><input type="text" inputmode="numeric" placeholder="—" aria-label="終了時間" /></td>
      <td class="time len">${end !== null && start !== null && end > start ? fmtLen(end - start) : ''}</td>`;
    const t = tr.querySelector('.title');
    t.textContent = s.title;
    if (s.dragonball) {
      const b = document.createElement('span');
      b.className = 'db';
      b.textContent = 'DB';
      b.title = 'ドラゴンボールの曲';
      t.appendChild(b);
    }
    if (check) {
      const n = document.createElement('span');
      n.className = `note ${check.kind}`;
      n.textContent = check.text;
      t.appendChild(n);
    }
    const recordedStart = app.starts[s.key] ?? null;
    if (recordedStart !== null) tr.classList.add('startDone');
    const timeInput = (input, field, value, placeholder) => {
      input.value = fmt(value);
      input.placeholder = placeholder;
      input.addEventListener('focus', () => select(s.key, { seek: false }));
      input.addEventListener('keydown', (e) => {
        e.stopPropagation();
        if (e.key === 'Enter') {
          e.preventDefault();
          input.blur();
        } else if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
          e.preventDefault();
          const d = e.shiftKey ? 0.1 : 1;
          step(e.key === 'ArrowUp' ? d : -d);
        } else if (e.key === 'Escape') {
          input.value = fmt(value);
          input.blur();
        }
      });
      // ↑ ↓・ホイールで 1 秒ずつ（空のときは、開始時間なら Excel の開始時間、終了時間なら今の時間から）
      const step = (d) => {
        const cur = parseTime(input.value);
        let base = cur === null || Number.isNaN(cur) ? null : cur;
        if (base === null) base = field === 'start' ? s.start : player.usable() ? tenths(player.time()) : null;
        if (base === null) return;
        // すぐ記録して、一覧を作り直したあとも同じ欄にカーソルを戻す
        setTime(s.key, field, tenths(base + d));
        const again = document.querySelector(`#songs tr[data-key="${CSS.escape(s.key)}"] td.${field} input`);
        again?.focus();
        again?.select();
      };
      input.addEventListener(
        'wheel',
        (e) => {
          if (document.activeElement !== input) return;
          e.preventDefault();
          step(e.deltaY < 0 ? 1 : -1);
        },
        { passive: false },
      );
      input.addEventListener('change', () => {
        const v = parseTime(input.value);
        if (Number.isNaN(v)) {
          showMessage(`「${input.value}」は時間として読めません。1:23:45 や 4:27 のように入力してください。`);
          input.value = fmt(value);
          return;
        }
        showMessage(null);
        setTime(s.key, field, v);
      });
    };
    const startInput = tr.querySelector('td.start input');
    // 開始時間：記録したものがあればそれ、無ければ Excel のもの（薄い字で表示）
    timeInput(startInput, 'start', recordedStart, s.start !== null ? fmt(s.start) : '（不明）');
    startInput.title =
      recordedStart !== null
        ? `記録した開始時間${s.start !== null && s.start !== recordedStart ? `（Excel では ${fmt(s.start)}）` : ''}。消すと Excel の開始時間に戻ります`
        : 'Excel の開始時間。直すときは入力するか、歌い始めで S キー';
    if (recordedStart !== null) startInput.classList.add('recorded');
    const input = tr.querySelector('td.end input');
    timeInput(input, 'end', end, '—');
    if (check) input.classList.add(check.kind);
    tr.addEventListener('click', (e) => {
      if (e.target instanceof HTMLInputElement) return;
      select(s.key, { seek: true });
    });
    tbody.appendChild(tr);
  });
}

function render() {
  renderVideoList();
  renderSongs();
  renderHeader();
}

function renderHeader() {
  const v = currentVideo();
  $('videoTitle').textContent = v ? `${v.date}　${v.title || ''}` : '';
  $('openOutside').hidden = !v;
  if (v) {
    const sel = app.songs.find((s) => s.key === app.selected);
    const t = sel ? ownStart(sel) : null;
    $('openOutside').href = v.kind === 'youtube' && t ? `${v.url}&t=${t}s` : v.kind === 'niconico' && t ? `${v.url}?from=${t}` : v.url;
  }
}

function scrollToSelected() {
  const tr = document.querySelector(`#songs tr[data-key="${CSS.escape(app.selected || '')}"]`);
  tr?.scrollIntoView({ block: 'nearest' });
}

function selectVideo(key, { keepSelection } = {}) {
  const changed = key !== app.videoKey;
  app.videoKey = key;
  savePref('video', key);
  const list = videoSongs();
  if (!keepSelection || !list.some((s) => s.key === app.selected)) {
    const pref = loadPref(`sel.${key}`);
    // 前回選んでいた曲、無ければまだ記録していない最初の曲
    app.selected = list.find((s) => s.key === pref)?.key ?? list.find((s) => endOf(s) === null)?.key ?? list[0]?.key ?? null;
  }
  render();
  const v = currentVideo();
  if (v && changed) {
    const i = list.findIndex((s) => s.key === app.selected);
    openPlayerFor(v, i >= 0 ? startOf(list, i) : 0);
  } else if (!v) openNone('動画がありません');
  scrollToSelected();
}

function select(key, { seek }) {
  app.selected = key;
  savePref(`sel.${app.videoKey}`, key);
  // 一覧は作り直さない（入力中の欄が消えないように）。選んだ行の色と見出しだけ変える
  document.querySelectorAll('#songs tr.selected').forEach((tr) => tr.classList.remove('selected'));
  document.querySelector(`#songs tr[data-key="${CSS.escape(key)}"]`)?.classList.add('selected');
  renderHeader();
  scrollToSelected();
  if (seek) {
    const list = videoSongs();
    const i = list.findIndex((s) => s.key === key);
    const t = i >= 0 ? startOf(list, i) : null;
    if (t !== null) player.seek(t);
  }
}

/** 開始時間（field = 'start'）か終了時間（'end'）を記録する。null で消す */
function setTime(key, field, seconds, { noUndo } = {}) {
  const store = field === 'start' ? app.starts : app.ends;
  // 記録が無かった（undefined）のか、空にした（null）のかを分けて覚える（元に戻すとき、記録が無い状態に戻すため）
  const prev = key in store ? store[key] : undefined;
  if (prev === seconds) return;
  if (!noUndo) app.undo.push({ key, field, prev });
  if (app.undo.length > 200) app.undo.shift();
  if (seconds === undefined) delete store[key];
  else store[key] = seconds;
  render();
  saveTime(key, field, seconds);
}

function setEnd(key, seconds, opts) {
  setTime(key, 'end', seconds, opts);
}

// ------------------------------------------------------------------ 操作

function selectedIndex() {
  return videoSongs().findIndex((s) => s.key === app.selected);
}

function mark() {
  const list = videoSongs();
  const i = selectedIndex();
  if (i < 0) return;
  if (!player.usable()) {
    showMessage('この動画はこの画面で再生していないので、今の時間が分かりません。右の一覧の「終了時間」に手で入力してください。');
    return;
  }
  const t = tenths(player.time());
  setEnd(list[i].key, t);
  if ($('autoNext').checked && i + 1 < list.length) {
    const next = list[i + 1];
    select(next.key, { seek: false });
    // 次の曲の始まりがもっと後なら、その少し前へ飛ぶ（間のトークを飛ばす。開始時間を記録しやすいよう 3 秒前）。前なら飛ばずにそのまま
    const ns = ownStart(next);
    if (ns !== null && ns > t + 3) player.seek(ns - 3);
  }
}

/** 今の時間を、選んでいる曲の開始時間にする */
function markStart() {
  const list = videoSongs();
  const i = selectedIndex();
  if (i < 0) return;
  if (!player.usable()) {
    showMessage('この動画はこの画面で再生していないので、今の時間が分かりません。右の一覧の「開始」に手で入力してください。');
    return;
  }
  setTime(list[i].key, 'start', tenths(player.time()));
}

function move(d) {
  const list = videoSongs();
  const i = selectedIndex();
  const j = Math.min(list.length - 1, Math.max(0, i + d));
  if (list[j]) select(list[j].key, { seek: true });
}

function nearNext() {
  const list = videoSongs();
  const i = selectedIndex();
  if (i < 0) return;
  const n = nextStartOf(list, i);
  if (n === null) {
    showMessage('次の曲の開始時間が分からないので飛べません。');
    return;
  }
  player.seek(n - 20);
  player.play();
}

/** この時間になったら止める（終了時間の確かめ用）。null で止めない */
let stopAt = null;
setInterval(() => {
  if (stopAt === null || !player.usable()) return;
  if (!player.playing()) return;
  if (player.time() >= stopAt) {
    stopAt = null;
    player.toggle();
  }
}, 30);

/** 終了時間の 3 秒前から再生して、終了時間で止める */
function replay() {
  const list = videoSongs();
  const i = selectedIndex();
  const end = i >= 0 ? endOf(list[i]) : null;
  if (end === null) return;
  player.seek(end - 3);
  stopAt = end;
  player.play();
}

/** 開始時間から再生する（歌い出しに合っているか） */
function replayStart() {
  const list = videoSongs();
  const i = selectedIndex();
  const st = i >= 0 ? startOf(list, i) : null;
  if (st === null) return;
  stopAt = null;
  player.seek(Math.max(0, st - 0.5));
  player.play();
}

/** 記録した時間を d 秒ずらす（field = 'start' | 'end'）。開始時間は記録が無ければ Excel のものから */
function nudge(d, field = 'end') {
  const list = videoSongs();
  const i = selectedIndex();
  if (i < 0) return;
  const s = list[i];
  const base = field === 'end' ? endOf(s) : ownStart(s);
  if (base === null) return;
  setTime(s.key, field, tenths(base + d));
  if ($('tuneReplay').checked && player.usable()) (field === 'end' ? replay : replayStart)();
}

function renderTune() {
  const list = videoSongs();
  const i = selectedIndex();
  const s = list[i];
  const st = s ? ownStart(s) : null;
  const en = s ? endOf(s) : null;
  $('tuneStart').textContent = st === null ? '—' : fmt(st);
  $('tuneEnd').textContent = en === null ? '—' : fmt(en);
  document.querySelectorAll('[data-nudge="start"]').forEach((b) => (b.disabled = st === null));
  document.querySelectorAll('[data-nudge="end"]').forEach((b) => (b.disabled = en === null));
  $('checkStart').disabled = !s || startOf(list, i) === null || !player.usable();
  $('checkEnd').disabled = en === null || !player.usable();
}

function undo() {
  const u = app.undo.pop();
  if (!u) return;
  setTime(u.key, u.field, u.prev, { noUndo: true });
  const s = app.songs.find((x) => x.key === u.key);
  if (s && s.video === app.videoKey) select(u.key, { seek: false });
}

function seekBy(d) {
  stopAt = null;
  player.seek(Math.round((player.time() + d) * 10) / 10);
}

document.addEventListener('keydown', (e) => {
  // 入力欄などで押したキーはここでは使わない（e.target で見る。入力欄が Enter で閉じたあとも同じキーで記録しないように）
  const tag = e.target instanceof Element ? e.target.tagName : document.activeElement?.tagName;
  if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') return;
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
    e.preventDefault();
    undo();
    return;
  }
  if (e.ctrlKey || e.metaKey) return;
  const k = e.key;
  if (e.altKey) {
    // Alt（Mac は option）＋ ← → で 0.1 秒
    if (k === 'ArrowLeft') seekBy(-0.1);
    else if (k === 'ArrowRight') seekBy(0.1);
    else return;
    e.preventDefault();
    return;
  }
  let handled = true;
  if (k === 'Enter') mark();
  else if (k === 's' || k === 'S') markStart();
  else if (k === ' ') player.toggle();
  else if (k === 'ArrowLeft') seekBy(e.shiftKey ? -1 : -5);
  else if (k === 'ArrowRight') seekBy(e.shiftKey ? 1 : 5);
  else if (k === 'j' || k === 'J') seekBy(-30);
  else if (k === 'l' || k === 'L') seekBy(30);
  else if (k === 'ArrowUp') move(-1);
  else if (k === 'ArrowDown') move(1);
  else if (k === 'n' || k === 'N') nearNext();
  else if (k === 'R') replayStart();
  else if (k === 'r') replay();
  else if (k === ',' || k === '<') seekBy(-0.1);
  else if (k === '.' || k === '>') seekBy(0.1);
  // 開始：[ ]（Shift を押しながらで 0.1 秒）　終了：− ＋（キーボードによって Shift が要る ＋ は 1 秒のまま。0.1 秒は 9 / 0）
  else if (e.code === 'BracketLeft' || k === '[' || k === '「') nudge(e.shiftKey ? -0.1 : -1, 'start');
  else if (e.code === 'BracketRight' || k === ']' || k === '」') nudge(e.shiftKey ? 0.1 : 1, 'start');
  else if (k === '-' || k === '_') nudge(-1, 'end');
  else if (k === '+' || k === '=' || k === ';') nudge(1, 'end');
  else if (k === '9') nudge(-0.1, 'end');
  else if (k === '0') nudge(0.1, 'end');
  else if (k === 'Delete' || k === 'Backspace') {
    const list = videoSongs();
    const i = selectedIndex();
    if (i >= 0 && endOf(list[i]) !== null) setEnd(list[i].key, null);
  } else handled = false;
  if (handled) e.preventDefault();
});

// 一覧・チェックなどを選んだあとも、キーボードの操作（Enter・S など）がそちらに取られないようフォーカスを外す
['rate', 'videoList', 'autoNext', 'source', 'upload', 'localFile', 'videoFile'].forEach((id) =>
  $(id).addEventListener('change', (e) => setTimeout(() => e.currentTarget?.blur?.() ?? $(id).blur(), 0)),
);

// ボタン（押したあとキーボードの操作がボタンに取られないよう、フォーカスを外す）
function onClick(id, fn) {
  $(id).addEventListener('click', (e) => {
    fn();
    e.currentTarget.blur();
  });
}
onClick('mark', mark);
onClick('markStart', markStart);
onClick('nearNext', nearNext);
onClick('checkEnd', replay);
onClick('checkStart', replayStart);
document.querySelectorAll('[data-nudge]').forEach((b) =>
  b.addEventListener('click', () => {
    nudge(Number(b.dataset.d), b.dataset.nudge);
    b.blur();
  }),
);
onClick('playPause', () => player.toggle());
document.querySelectorAll('[data-seek]').forEach((b) =>
  b.addEventListener('click', () => {
    seekBy(Number(b.dataset.seek));
    b.blur();
  }),
);
$('rate').addEventListener('change', (e) => {
  player.rate(Number(e.target.value));
  e.target.blur();
});
$('videoList').addEventListener('change', (e) => {
  selectVideo(e.target.value);
  e.target.blur();
});
$('autoNext').addEventListener('change', (e) => {
  savePref('autoNext', e.target.checked ? '1' : '0');
  e.target.blur();
});
$('autoNext').checked = loadPref('autoNext') !== '0';
$('tuneReplay').checked = loadPref('tuneReplay') !== '0';
$('tuneReplay').addEventListener('change', (e) => {
  savePref('tuneReplay', e.target.checked ? '1' : '0');
  e.target.blur();
});

$('source').addEventListener('change', async (e) => {
  try {
    applyState(await api('/api/source', { name: e.target.value }));
  } catch (err) {
    showMessage(String(err.message || err), 'error');
  }
  e.target.blur();
});

$('upload').addEventListener('change', async (e) => {
  const f = e.target.files?.[0];
  e.target.value = '';
  if (!f) return;
  try {
    applyState(await api(`/api/upload?name=${encodeURIComponent(f.name)}`, await f.arrayBuffer(), true));
    showMessage(`「${f.name}」を取り込みました。`, 'ok');
  } catch (err) {
    showMessage(String(err.message || err), 'error');
  }
});

$('videoFile').addEventListener('change', async (e) => {
  const v = currentVideo();
  if (!v || e.target.value === '__picked') return;
  // ほかの場所から選んだものはやめる
  const old = app.localFiles.get(v.key);
  if (old) {
    URL.revokeObjectURL(old.url);
    app.localFiles.delete(v.key);
  }
  try {
    applyState(await api('/api/localvideo', { key: v.key, name: e.target.value || null }));
    openPlayerFor(v, player.usable() ? player.time() : selectedStart());
  } catch (err) {
    showMessage(String(err.message || err), 'error');
  }
});

for (const [id, which, label] of [['openImport', 'import', '取り込んだExcel'], ['openExport', 'export', '書き出したExcel']]) {
  onClick(id, async () => {
    try {
      await api('/api/openfolder', { which });
      showMessage(`「${label}」フォルダを開きました。`, 'ok');
    } catch (err) {
      showMessage(String(err.message || err), 'error');
    }
  });
}

onClick('openFolder', async () => {
  try {
    await api('/api/openfolder', { which: 'videos' });
    showMessage('videos フォルダを開きました。動画ファイルを入れたら、この画面に戻ってください（自動で読み込みます）。', 'ok');
  } catch (err) {
    showMessage(String(err.message || err), 'error');
  }
});

// ほかの画面（フォルダなど）から戻ってきたら、videos フォルダのファイルを読み直す
let lastFocusRefresh = 0;
window.addEventListener('focus', () => {
  if (Date.now() - lastFocusRefresh < 1000) return;
  lastFocusRefresh = Date.now();
  refresh();
});

// 動画ファイルを再生できないとき（形式が対応していないなど）
$('local').addEventListener('error', () => {
  const err = $('local').error;
  if (!err) return;
  showMessage(
    err.code === 4
      ? 'この動画ファイルはブラウザで再生できない形式です。MP4（H.264）や WebM で保存したものを使ってください。'
      : `動画ファイルを読み込めませんでした（${err.message || err.code}）。`,
    'error',
  );
});

$('localFile').addEventListener('change', (e) => {
  const f = e.target.files?.[0];
  e.target.value = '';
  const v = currentVideo();
  if (!f || !v) return;
  const old = app.localFiles.get(v.key);
  if (old) URL.revokeObjectURL(old.url);
  app.localFiles.set(v.key, { url: URL.createObjectURL(f), name: f.name });
  const list = videoSongs();
  const i = selectedIndex();
  openPlayerFor(v, i >= 0 ? startOf(list, i) : 0);
});

$('export').addEventListener('click', async (e) => {
  e.currentTarget.blur();
  try {
    const r = await api('/api/export', {});
    const parts = Object.entries(r.counts).map(([what, n]) => `${what} ${n} 曲`);
    showMessage(`「${r.file}」を作りました（${parts.join('、')}）。\n場所：${r.folder}\n元の Excel はそのままです。`, 'ok');
    refresh();
  } catch (err) {
    showMessage(String(err.message || err), 'error');
  }
});

// 今の時間と、いま流れている曲
setInterval(() => {
  const t = player.usable() ? player.time() : null;
  $('now').textContent = t === null ? '—:—:—' : fmtFine(t);
  renderTune();
  $('mark').disabled = !player.usable() || app.selected === null;
  $('markStart').disabled = $('mark').disabled;
  const list = videoSongs();
  let cur = null;
  if (t !== null)
    list.forEach((s, i) => {
      const st = startOf(list, i);
      if (st !== null && st <= t) cur = s;
    });
  $('nowSong').textContent = cur ? `いま：${cur.title}` : '';
}, 200);

window.addEventListener('beforeunload', () => {
  for (const f of app.localFiles.values()) URL.revokeObjectURL(f.url);
});

refresh();
