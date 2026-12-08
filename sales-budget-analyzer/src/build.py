#!/usr/bin/env python3
"""ツールのHTMLを組み立てる。

  python3 sales-budget-analyzer/src/build.py [SheetJSのxlsx.full.min.jsのパス]

- dist/app.html            : Claudeのページ（Artifact）用。<!doctype> などは付けない
- index.html               : ブラウザで開く版（SheetJSはCDNから読み込む）
- 予算差異アナライザー.html : SheetJSを埋め込んだ1ファイル版（オフラインで動く）
- gas/index.html            : Apps Script ウェブアプリ用（index.html と同じ中身。Code.gs と一緒にプロジェクトへ入れる）
  1ファイル版はSheetJSのパスを渡したときだけ作る（npm i xlsx@0.18.5 の dist/xlsx.full.min.js）
"""
import os, sys
here = os.path.dirname(os.path.abspath(__file__))
root = os.path.dirname(here)
t = open(os.path.join(here, 'template.html'), encoding='utf-8').read()
c = open(os.path.join(here, 'core.js'), encoding='utf-8').read()
# 版：ソース（template・core・Code.gs）の中身から作る短い記号。Code.gs にも同じ版を書き込み、画面で食い違いを知らせる
import hashlib, re
gs_path = os.path.join(root, 'gas', 'Code.gs')
gs = open(gs_path, encoding='utf-8').read()
VER_RE = re.compile(r"const APP_VERSION = '[^']*';")
ver = hashlib.sha1((t + c + VER_RE.sub('', gs)).encode('utf-8')).hexdigest()[:7]
gs2 = VER_RE.sub(f"const APP_VERSION = '{ver}';", gs)
if gs2 != gs: open(gs_path, 'w', encoding='utf-8').write(gs2)
t = t.replace('/*VER*/', ver)
# 読み取り方の版：core.js と readOneInner（ファイルを読む部分）から作る。画面だけの変更では変わらないので、共有の読み取り結果を使い続けられる
_i = t.index('async function readOneInner'); _j = t.index('\n  }\n', _i)
pver = hashlib.sha1((c + t[_i:_j]).encode('utf-8')).hexdigest()[:7]
t = t.replace('/*PVER*/', pver)
# 各店の推移表をまとめる部分は別の<script>へ（Apps Script で読めなくても、ほかの機能は動くように）
_a = c.index('// ==MERGE-START=='); _b = c.index('// ==MERGE-END==')
c_merge = c[_a:_b]; c = c[:_a] + c[_b:]
t = t.replace('/*MERGE*/', c_merge)
page = t.replace('/*CORE*/', c)
# Apps Script は「http://」（httpsでないURL）以降を消すため、スクリプトが壊れる（文字列なら 'http:\/\/…' と書く）
if 'http://' in page: raise SystemExit('ページに「http://」があります。文字列の中なら http:\\/\\/ と書いてください: 行 ' + str(page[:page.index('http://')].count('\n') + 1))
# Apps Script の HtmlService は「<?」をテンプレートの記号として扱い、その先のスクリプトが壊れる（「SHEET_CUR is not defined」）
if '<?' in page: raise SystemExit('ページに「<?」があります。\'<\' + \'?\' のように分けて書いてください: 行 ' + str(page[:page.index('<?')].count('\n') + 1))
os.makedirs(os.path.join(root, 'dist'), exist_ok=True)
open(os.path.join(root, 'dist', 'app.html'), 'w', encoding='utf-8').write(page)
doc = ('<!doctype html>\n<html lang="ja"><head><meta charset="utf-8">'
       '<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover"></head><body>\n'
       + page + '\n</body></html>\n')
open(os.path.join(root, 'index.html'), 'w', encoding='utf-8').write(doc)
# Apps Script ウェブアプリ用（SheetJSはCDNから。社内ネットワークで読めない場合は1ファイル版を index.html として使う）
os.makedirs(os.path.join(root, 'gas'), exist_ok=True)
open(os.path.join(root, 'gas', 'index.html'), 'w', encoding='utf-8').write(doc)

if len(sys.argv) > 1:
    lib = open(sys.argv[1], encoding='utf-8').read()
    tag = '<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>'
    assert doc.count(tag) == 1
    one = doc.replace(tag, '<!-- SheetJS Community Edition 0.18.5 (Apache-2.0) を埋め込み。インターネットに接続していなくても動きます -->\n<script>\n' + lib + '\n</script>')
    open(os.path.join(root, '予算差異アナライザー.html'), 'w', encoding='utf-8').write(one)

print('built 版', ver)
