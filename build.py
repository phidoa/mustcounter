"""マストカウンターのサイトを作る。

使い方
  python build.py                 … 環境変数 EXCEL_URL（OneDriveの共有リンク）からExcelを取得して site/ を作る
  python build.py --file x.xlsm   … 手元のExcelから site/ を作る（試験用）
  どちらも環境変数 APP_PASSWORD（合言葉）が必要。データは合言葉で暗号化してページに入れる（平文では公開しない）

出力
  site/        … 公開するファイル一式
  data-hash.txt … 表示データの指紋（前回と同じなら公開を省略するために使う）
"""
import base64, datetime, hashlib, hmac, io, json, os, shutil, sys, urllib.parse, urllib.request
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.abspath(__file__))
SHEETS = ['あ行', 'か行', 'さ行', 'た行', 'な・は行', 'ま行', 'や・ら・わ行']
K9 = '追加召喚系'
UA = {'User-Agent': 'Mozilla/5.0 (mustcounter-builder)'}


# ---------- 1. OneDrive から Excel を取得 ----------
def _get(url):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.geturl(), r.read()


def _with_download(url):
    p = urllib.parse.urlsplit(url)
    q = [(k, v) for k, v in urllib.parse.parse_qsl(p.query, keep_blank_values=True) if k != 'download']
    q.append(('download', '1'))
    return urllib.parse.urlunsplit((p.scheme, p.netloc, p.path, urllib.parse.urlencode(q), ''))


def _shares_api(url):
    token = 'u!' + base64.urlsafe_b64encode(url.encode()).decode().rstrip('=')
    return f'https://api.onedrive.com/v1.0/shares/{token}/root/content'


def _why(e):
    # ログは公開されるため、URL を含めずに原因の種類だけを残す
    code = getattr(e, 'code', None)
    return f'HTTP {code}' if code else type(e).__name__


def download_excel(share_url):
    """共有リンクの形が違っても取れるよう、いくつかの方法を順に試す。Excel（zip形式）が返れば成功。
    公開リポジトリでは実行ログが誰でも見られるので、リンクやその変形はログに一切出さない。"""
    tried = []
    cands = [_with_download(share_url)]
    try:
        final, _ = _get(share_url)               # 短縮リンク（1drv.ms）を展開
        if final != share_url:
            cands.append(_with_download(final))
    except Exception as e:
        tried.append(f'リンクの展開 -> {_why(e)}')
    cands += [_shares_api(share_url)]
    for n, u in enumerate(cands, 1):
        try:
            _, body = _get(u)
            if body[:2] == b'PK':
                print(f'Excel を取得しました（方法{n}、{len(body):,} バイト）')
                return body
            tried.append(f'方法{n} -> Excel ではない応答')
        except Exception as e:
            tried.append(f'方法{n} -> {_why(e)}')
    raise SystemExit('Excel を取得できませんでした。共有リンクが「リンクを知っていれば誰でも表示可能」か確認してください。\n'
                     + '\n'.join('  ' + t for t in tried))


# ---------- 2. Excel を読み取る ----------
def parse_sheet(ws):
    hdr = next(r for r in range(1, 15) if ws.cell(r, 2).value == 'カード名')
    nrow = next(r for r in range(hdr + 1, ws.max_row + 1) if ws.cell(r, 2).value == '備考')
    drow = next((r for r in range(1, hdr) if ws.cell(r, 2).value == '更新日'), None)
    urow = next((r for r in range(1, hdr) if ws.cell(r, 2).value == '更新者'), None)
    tcols = [h.column - 2 for h in ws[hdr] if h.value == '評価' and ws.cell(hdr - 1, h.column - 2).value]
    rows = []; kind = None; base = None
    for r in range(hdr + 1, nrow):
        if ws.cell(r, 1).value: kind = ws.cell(r, 1).value
        if ws.cell(r, 2).value: base = ws.cell(r, 2).value
        name = base
        if kind == K9 and tcols:
            sub = ws.cell(r, tcols[0]).value
            name = f'{base}（{sub}）' if sub else base
        rows.append((r, kind, name))
    return hdr, nrow, drow, urow, tcols, rows


def to_data(xbytes):
    wb = openpyxl.load_workbook(io.BytesIO(xbytes))
    cards = []; seen = set()
    for sn in SHEETS:                      # カード一覧＝全シートの和集合（あ行の並びが基準）
        *_, rows = parse_sheet(wb[sn])
        for _, k, n in rows:
            if (k, n) not in seen:
                seen.add((k, n)); cards.append({'k': k, 'n': n})
    idx = {(c['k'], c['n']): i for i, c in enumerate(cards)}
    decks = []
    for sn in SHEETS:
        ws = wb[sn]
        hdr, nrow, drow, urow, tcols, rows = parse_sheet(ws)
        for tc in tcols:
            d = ws.cell(drow, tc).value if drow else None
            e = {}
            for r, k, n in rows:
                ev = ws.cell(r, tc + 2).value
                how = ws.cell(r, tc + 1).value if k == K9 else ws.cell(r, tc).value
                ev = str(ev).strip() if ev is not None else None
                if ev == '－': ev = '-'
                how = str(how).strip() if how is not None else None
                if ev is None and how is None: continue
                e[str(idx[(k, n)])] = [ev, how]
            decks.append({'g': sn, 'n': ws.cell(hdr - 1, tc).value,
                          'date': d.strftime('%Y-%m-%d') if isinstance(d, datetime.datetime) else None,
                          'by': ws.cell(urow, tc).value if urow else None,
                          'note': ws.cell(nrow, tc).value, 'e': e})
    b = wb['基本情報']
    legend = [{'s': b.cell(r, 3).value, 'r': b.cell(r, 2).value, 'd': b.cell(r, 4).value} for r in range(9, 16)]
    return {'legend': legend, 'cards': cards, 'decks': decks}


# ---------- 3. サイトを作る ----------
SW = """const CACHE = 'mc-{ver}';
const FILES = ['./', 'index.html', 'manifest.webmanifest', 'icon-180.png', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => {{
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
}});
self.addEventListener('activate', e => {{
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
}});
// ページ本体はネット優先（つながれば最新データ）、つながらなければ保存済みのものを表示
self.addEventListener('fetch', e => {{
  if (e.request.method !== 'GET') return;
  if (e.request.mode === 'navigate') {{
    e.respondWith(fetch(e.request).then(r => {{ const c = r.clone(); caches.open(CACHE).then(x => x.put('index.html', c)); return r; }})
      .catch(() => caches.match('index.html')));
    return;
  }}
  e.respondWith(caches.match(e.request).then(r => r || fetch(e.request)));
}});
"""
MANIFEST = {"name": "マストカウンター", "short_name": "マストカウンター", "description": "手札誘発・まくり札の刺さり具合",
            "start_url": "./", "scope": "./", "display": "standalone", "background_color": "#1d1c22",
            "theme_color": "#1d1c22", "lang": "ja",
            "icons": [{"src": "icon-192.png", "sizes": "192x192", "type": "image/png"},
                      {"src": "icon-512.png", "sizes": "512x512", "type": "image/png"},
                      {"src": "icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "maskable"}]}


# 合言葉からの鍵作り（ページ側の WebCrypto と同じ条件）。salt を固定にしているのは、
# データを更新しても端末に記憶した鍵がそのまま使えるようにするため。
SALT = hashlib.sha256(b'mustcounter/v1').digest()[:16]
ITER = 600_000


def build_site(data, outdir, password):
    key = hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'), SALT, ITER, dklen=32)
    body = json.dumps(data, ensure_ascii=False, sort_keys=True, separators=(',', ':'))
    # 変化の検出用の指紋。合言葉を変えたときも変わるよう、鍵で HMAC を取る（指紋から中身や合言葉は分からない）
    digest = hmac.new(key, body.encode('utf-8'), hashlib.sha256).hexdigest()
    today = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).strftime('%Y-%m-%d')
    plain = json.dumps(dict(data, asof=today), ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    iv = os.urandom(12)
    enc = {'v': 1, 'salt': base64.b64encode(SALT).decode(), 'iter': ITER, 'iv': base64.b64encode(iv).decode(),
           'ct': base64.b64encode(AESGCM(key).encrypt(iv, plain, None)).decode()}
    tpl = open(os.path.join(ROOT, 'template', 'index.html'), encoding='utf8').read()
    assert '__DATA__' in tpl
    if os.path.isdir(outdir): shutil.rmtree(outdir)
    os.makedirs(outdir)
    open(os.path.join(outdir, 'index.html'), 'w', encoding='utf8').write(tpl.replace('__DATA__', json.dumps(enc)))
    open(os.path.join(outdir, 'sw.js'), 'w', encoding='utf8').write(SW.format(ver=f'{today}-{digest[:8]}'))
    json.dump(MANIFEST, open(os.path.join(outdir, 'manifest.webmanifest'), 'w', encoding='utf8'), ensure_ascii=False, indent=1)
    open(os.path.join(outdir, 'robots.txt'), 'w').write('User-agent: *\nDisallow: /\n')
    for n in ('icon-180.png', 'icon-192.png', 'icon-512.png'):
        shutil.copy(os.path.join(ROOT, 'assets', n), outdir)
    return digest


def main():
    password = os.environ.get('APP_PASSWORD', '')
    if len(password) < 8:
        raise SystemExit('合言葉（APP_PASSWORD）が未設定か短すぎます（8文字以上）。データを守るため公開を中止しました。')
    if '--file' in sys.argv:
        xbytes = open(sys.argv[sys.argv.index('--file') + 1], 'rb').read()
    else:
        url = os.environ.get('EXCEL_URL', '').strip()
        if not url:
            raise SystemExit('EXCEL_URL（OneDriveの共有リンク）が設定されていません。')
        xbytes = download_excel(url)
    data = to_data(xbytes)
    n_eval = sum(1 for d in data['decks'] for v in d['e'].values() if v[0] is not None)
    print(f"デッキ {len(data['decks'])} 件 / カード {len(data['cards'])} 枚 / 評価 {n_eval} 件")
    digest = build_site(data, os.path.join(ROOT, 'site'), password)
    open(os.path.join(ROOT, 'data-hash.txt'), 'w').write(digest + '\n')
    print('データの指紋:', digest)


if __name__ == '__main__':
    main()
