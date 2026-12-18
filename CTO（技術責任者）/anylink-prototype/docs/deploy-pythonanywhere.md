# PythonAnywhere（無料プラン）で公開する手順

作成：2026-12-18。山田さんの指定「簡単で無料」により選んだ公開先。**まだアカウントは作っていない（登録は山田さん本人が行う）。**

## なぜ PythonAnywhere か

| 候補 | 無料で使えるか | 今の作り（Flask＋SQLite）のまま載るか |
|---|---|---|
| PythonAnywhere 無料（Beginner） | 使える | 載る。アカウントのディスクにDBファイルを置ける |
| Render 無料 | 使える | 載らない。無料のWebサービスはディスクが残らず、再起動・15分放置の停止のたびにDBが消える。無料Postgresは期限付き |
| Fly.io・Railway・Cloud Run など | 無料枠がない、または登録にカードが要る | ― |

## 無料プランの制限（2026-12-18 時点で確かめられた範囲）

- Webアプリ1つ。ディスク512MB。CPU 100秒/日（第三者のまとめサイト。公式ページはこの作業環境から開けず未確認）
- 2026-01-15 以降、使われていないWebアプリは **1か月で止まる**。管理画面の Web タブで延長ボタンを押す（公式ブログ 2025-12）
- 2026-01-15 以降に作ったアカウントは、MySQL と定期実行が使えない（第三者のまとめ。未確認）。SQLite を使うので影響なし
- 外向きの通信は許可リストのサイトだけ。**api.stripe.com が入っているかは未確認**（決済テストを公開先から行うときに要確認）。メール送信（SMTP）もできない見込みのため、パスワード再設定メールは送れない
- URL は `https://ユーザー名.pythonanywhere.com`。独自ドメインは有料プランのみ

## 手順（アカウントを作ったあと）

1. Bash コンソールを開き、取得する
   ```bash
   git clone -b claude/wizardly-newton-c35sjb https://github.com/zeroenhouse/my-first-claude-app.git
   cd "my-first-claude-app/CTO（技術責任者）/anylink-prototype"
   python3 -m venv ~/anylink-venv && ~/anylink-venv/bin/pip install -r requirements.txt
   python3 -c "import secrets; print(secrets.token_hex(32))"   # 秘密鍵。控えておく
   ```
   リポジトリが非公開のときは、GitHub の個人用アクセストークンを使って clone する。
2. Web タブ → Add a new web app → Manual configuration → 最新の Python を選ぶ
3. Virtualenv 欄に `/home/ユーザー名/anylink-venv`
4. WSGI configuration file を次の内容に置き換える（ユーザー名と秘密鍵を入れる）
   ```python
   import os, sys
   path = "/home/ユーザー名/my-first-claude-app/CTO（技術責任者）/anylink-prototype"
   sys.path.insert(0, path)
   os.environ.update({
       "ANYLINK_ENV": "production",
       "ANYLINK_SECRET_KEY": "1で作った秘密鍵",
       "ANYLINK_DB": "/home/ユーザー名/anylink.sqlite3",
       "ANYLINK_ADMIN_HANDLES": "運営用に登録するID",
       "ANYLINK_MAIL_BACKEND": "outbox",
       "ANYLINK_MAIL_OUTBOX": "/home/ユーザー名/outbox",
   })
   from wsgi import app as application
   ```
5. Web タブの Security で **Force HTTPS** をオンにし、Reload を押す
6. `https://ユーザー名.pythonanywhere.com/healthz` が `{"ok": true}` を返せば公開できている

更新するときは、コンソールで `git pull` してから Web タブで Reload。

## 公開後に確かめること（要確認）

- パスワード再設定のリンクが `https://` で作られるか。`http://` になる場合は `ANYLINK_TRUST_PROXY=1` を足す
- Stripe テストキーを入れたとき、api.stripe.com に接続できるか
- 1か月ごとの延長を忘れない仕組み（カレンダー登録など）
