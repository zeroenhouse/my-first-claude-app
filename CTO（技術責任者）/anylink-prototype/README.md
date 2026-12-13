# ANYLINK 試作（技術検証 L4 用）

`reports/ANYLINK 事業実現可能性調査.md` の推奨構成のうち、規約上いま作れる部分を動かして確かめるための試作。認証なし・ローカル専用。実際の取引には使わない。

![ショップ画面](docs/shop.png)

## 入っている機能

| 機能 | 中身 | 根拠・制約 |
|---|---|---|
| 自分のIDを持ち込むリンク生成 | 商品URLから、利用者自身の Amazon トラッキングID・楽天アフィリエイトID・バリューコマース sid/pid でリンクを作る。元URLに付いた他人のタグは外す | Amazon・楽天は運営会社が一括受領して還元する形が禁止（Amazon 参加要件 6(g)・2(b)、楽天パートナー規約）。運営会社のIDは入れない |
| 個人ショップ | 商品棚と自分の商品を1ページに並べる。ページ冒頭と各リンクに PR 表示、リンクは `rel="sponsored nofollow"` | ステマ告示 Q&A Q13（冒頭1行だけでは不明瞭な場合がある）を受けて、リンクごとにも表示 |
| クリック計測 | `/go/<id>` 経由でクリック数を数えてから転送 | Amazon には利用者別のサブタグを送らない（参加要件 2(b)） |
| 自分の商品の販売と紹介料 | Stripe Connect の separate charges and transfers。売主・紹介者・運営会社・Stripe手数料に分ける。紹介は1段、自己紹介は紹介料なし | 国内（JP）同士のみ。Stripe 禁止業種（手数料型のマルチ商法）に当たらないよう1段に限定 |
| 報酬台帳と80%分配 | ASP の成果CSVを取り込み、発生→確定→入金→振込の状態を管理。入金済みの分だけ、最低3,000円以上で振込データを作る | 運営会社が承諾を得て一括受領する案件（バリューコマース第11条・第14条、A8.net）だけが対象。先払いしない |

## 動かし方

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python -m pytest -q          # 26件
ANYLINK_DB=./demo.sqlite3 .venv/bin/python -m anylink.app   # http://127.0.0.1:5000
```

`STRIPE_SECRET_KEY` を設定しないと、決済は金額計算だけ（DryRun）で、Stripe には接続しない。テスト用キー（`sk_test_`）を入れるとテストモードで Express アカウント作成・決済・送金まで実際に API を呼ぶ。本番キー（`sk_live_`）は受け付けない。クラウドの作業環境では `api.stripe.com` への接続許可も要る。

## まだ確かめていないこと

- Stripe Connect の部分。テスト用の Stripe アカウントで Connect の利用登録がまだのため、Express アカウントの作成と売主・紹介者への送金は試せていない（2026-12-13 時点）。
- 振込データの形式。いまは確認用CSV。GMOあおぞらネット銀行の総合振込API・全銀フォーマットには、法人口座を開いて仕様書を見てから合わせる。
- 入金後の成果否認（クローバック）。翌月の支払いから差し引く処理は未実装。
- 商品情報の自動取得。Amazon Creators API・楽天商品検索APIは利用者または運営会社の承認済みIDが要るため、いまは商品名を手入力。
- 認証、本人確認、多要素認証、不正検知、利用規約への同意画面。

## Stripe テストモードで確かめたこと（2026-12-13）

| 項目 | 結果 |
|---|---|
| 接続先 | 日本（JP）のテスト用アカウント、円建て、livemode=false |
| カード決済 | 5,000円（Visa テストカード）・1,500円（JCB テストカード）ともに成功。試作の `StripeTestGateway` 経由でも 5,000円が成功し、transfer_group が付くことを確認 |
| 手数料の実額 | 5,000円 → 198円（手数料180円＋消費税18円）、1,500円 → 59円（54円＋5円）。3.6%だけで見積もると約1割少なくなる |
| Connect | `You can only create new accounts if you've signed up for Connect` で止まった（Express・Custom・controller 指定のいずれも同じ。2026-12-13 に再確認）。キーの属するサンドボックス「ANYLINKサンドボックス」で Connect を有効にすれば、`scripts/stripe_connect_e2e.py` で売主・紹介者のアカウント作成から振り分け・返金時の取り消しまで通せる |
| 注意 | API の `payment_method_types` 指定は使えなくなっていた。`automatic_payment_methods` に変更済み。社内プロキシ経由では `STRIPE_CA_BUNDLE` に証明書を指定する |

## 金額の決め方（仮置き）

- 運営会社手数料 5%（`sales.PLATFORM_FEE_PERCENT`）
- Stripe 国内カード手数料 3.6%（切り上げ）＋その消費税10%（切り捨て）、売主負担。実質約3.96%
- 報酬の利用者分 80%、切り捨て。端数は運営会社分（`ledger.split`）
- 振込手数料 100円/件、運営会社負担（GMOあおぞら 他行宛て、2026-08-17以降）
