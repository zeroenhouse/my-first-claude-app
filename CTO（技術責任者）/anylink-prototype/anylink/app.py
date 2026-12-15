"""ANYLINK 試作（L4技術検証用）。認証は入れていない。ローカルで動かす前提。"""

from __future__ import annotations

import csv
import io
import json
import os
import re
from datetime import date

from flask import Flask, abort, g, redirect, render_template_string, request, url_for

from . import ledger, sales
from .db import connect
from .linkgen import AffiliateIds, LinkError, build_link

HANDLE_RE = re.compile(r"^[a-z0-9_]{3,20}$")
PR_NOTICE = "【PR】このページには広告（アフィリエイトリンク）が含まれます。リンク先で購入されると、紹介者に報酬が支払われることがあります。"

BASE = """<!doctype html><html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>{{ title }} | ANYLINK試作</title>
<style>body{font-family:sans-serif;max-width:760px;margin:2em auto;padding:0 1em;line-height:1.6}
.pr{background:#fff4d6;border:1px solid #e0b84c;padding:.5em .8em;font-size:.9em}
.tag{display:inline-block;background:#e0b84c;color:#000;font-size:.75em;padding:0 .4em;border-radius:3px}
.err{color:#b00020}.muted{color:#666;font-size:.9em}li{margin:.4em 0}input,textarea{width:100%}
</style></head><body><p class="muted"><a href="/">ANYLINK 試作</a>（テスト用。実際の取引には使わない）</p>
{% if error %}<p class="err">{{ error }}</p>{% endif %}{{ body|safe }}</body></html>"""


def page(title: str, body_tpl: str, error: str | None = None, **ctx):
    body = render_template_string(body_tpl, **ctx)
    return render_template_string(BASE, title=title, body=body, error=error)


def create_app(db_path: str | None = None, gateway=None, refund_fee_bearer: str | None = None) -> Flask:
    app = Flask(__name__)
    app.config["DB_PATH"] = db_path or os.environ.get("ANYLINK_DB", "anylink.sqlite3")
    app.config["GATEWAY"] = gateway or sales.gateway_from_env()
    # 返金時に戻らない Stripe 手数料の負担者。platform（初期値）/ seller。環境変数 ANYLINK_REFUND_FEE_BEARER でも指定できる
    bearer = refund_fee_bearer or sales.refund_fee_bearer_from_env()
    if bearer not in sales.REFUND_FEE_BEARERS:
        raise sales.SaleError(f"返金手数料の負担者が不正です: {bearer}")
    app.config["REFUND_FEE_BEARER"] = bearer

    def db():
        if "db" not in g:
            g.db = connect(app.config["DB_PATH"])
        return g.db

    @app.teardown_appcontext
    def close_db(_exc):
        conn = g.pop("db", None)
        if conn is not None:
            conn.close()

    def get_user(handle: str):
        row = db().execute("SELECT * FROM users WHERE handle=?", (handle,)).fetchone()
        if row is None:
            abort(404)
        return row

    @app.get("/")
    def index():
        users = db().execute("SELECT handle, display_name FROM users ORDER BY id").fetchall()
        return page("トップ", """
<h1>ANYLINK 試作</h1>
<p>商品URLを貼ると、あなた自身のアフィリエイトIDでリンクを作り、商品棚に並べます。自分の商品も売れます。</p>
<h2>登録</h2>
<form method="post" action="/signup">
<label>ID（半角英小文字・数字・_ 3〜20字）<input name="handle" required></label>
<label>表示名<input name="display_name" required></label>
<label>メール<input name="email" type="email" required></label>
<button>登録する</button></form>
<h2>ショップ一覧</h2><ul>{% for u in users %}<li><a href="/u/{{ u.handle }}">{{ u.display_name }}</a></li>{% endfor %}</ul>
<p class="muted"><a href="/admin">運営画面（報酬台帳）</a> ／ 決済モード: {{ 'Stripeテスト' if live else '計算のみ（Stripe未接続）' }}</p>
""", users=users, live=app.config["GATEWAY"].live)

    @app.post("/signup")
    def signup():
        handle = request.form.get("handle", "").strip().lower()
        name = request.form.get("display_name", "").strip()
        email = request.form.get("email", "").strip()
        if not HANDLE_RE.match(handle) or not name or "@" not in email:
            return page("登録", "", error="入力を確認してください"), 400
        try:
            db().execute("INSERT INTO users (handle, display_name, email) VALUES (?, ?, ?)",
                         (handle, name, email))
            db().commit()
        except Exception:
            return page("登録", "", error="そのIDは使われています"), 400
        return redirect(url_for("settings", handle=handle))

    @app.route("/u/<handle>/settings", methods=["GET", "POST"])
    def settings(handle):
        user = get_user(handle)
        error = None
        if request.method == "POST":
            f = {k: (request.form.get(k) or "").strip() or None for k in (
                "amazon_tag", "rakuten_id", "vc_sid", "vc_pid", "bank_code", "branch_code",
                "account_type", "account_number", "account_holder_kana")}
            errors = AffiliateIds(f["amazon_tag"], f["rakuten_id"], f["vc_sid"], f["vc_pid"]).validate()
            if errors:
                error = " / ".join(errors)
            else:
                db().execute("""UPDATE users SET amazon_tag=?, rakuten_id=?, vc_sid=?, vc_pid=?, bank_code=?,
                                branch_code=?, account_type=?, account_number=?, account_holder_kana=?
                                WHERE id=?""", (*f.values(), user["id"]))
                db().commit()
                return redirect(url_for("shop", handle=handle))
        return page("設定", """
<h1>{{ u.display_name }} さんの設定</h1>
<p>各ASPには、ご自身で登録してIDを取得してください。ANYLINKはあなたのIDをリンクに入れるだけで、報酬はASPからあなたに直接支払われます。</p>
<p class="pr">各ASPの管理画面で、あなたのショップのURL <code>{{ request.host_url }}u/{{ u.handle }}</code> を「サイト（メディア）」として必ず登録してください。
登録の無いURLでリンクを使うと、契約解除の対象になることがあります。Amazonは内容の少ないページだけでは審査に通りにくいため、
ご自身のブログやSNSも併せて登録しておくことをおすすめします。</p>
<form method="post">
<label>AmazonアソシエイトのトラッキングID（例: name-22）<input name="amazon_tag" value="{{ u.amazon_tag or '' }}"></label>
<label>楽天アフィリエイトID<input name="rakuten_id" value="{{ u.rakuten_id or '' }}"></label>
<label>バリューコマース sid（Yahoo!ショッピング）<input name="vc_sid" value="{{ u.vc_sid or '' }}"></label>
<label>バリューコマース pid<input name="vc_pid" value="{{ u.vc_pid or '' }}"></label>
<h3>報酬の振込先（運営会社が一括受領する案件用）</h3>
<label>銀行コード<input name="bank_code" value="{{ u.bank_code or '' }}"></label>
<label>支店コード<input name="branch_code" value="{{ u.branch_code or '' }}"></label>
<label>預金種目（普通/当座）<input name="account_type" value="{{ u.account_type or '' }}"></label>
<label>口座番号<input name="account_number" value="{{ u.account_number or '' }}"></label>
<label>口座名義（カナ）<input name="account_holder_kana" value="{{ u.account_holder_kana or '' }}"></label>
<button>保存</button></form>
<h3>自分の商品を売る・紹介料を受け取る</h3>
<p>本人確認と受け取り口座の登録は Stripe の画面で行います。ANYLINK は本人確認書類や口座番号を預かりません。</p>
<p><a href="{{ url_for('stripe_onboarding', handle=u.handle) }}">Stripe で本人確認・口座登録をする</a></p>""", error=error, u=user)

    def ensure_stripe_account(user):
        if user["stripe_account"]:
            return user["stripe_account"]
        acct = app.config["GATEWAY"].create_connected_account(user["email"])
        db().execute("UPDATE users SET stripe_account=? WHERE id=?", (acct, user["id"]))
        db().commit()
        return acct

    @app.get("/u/<handle>/stripe")
    def stripe_onboarding(handle):
        """Stripe の登録画面（Account Links）へ送る。リンクは約5分・1回限りなので毎回作り直す。"""
        user = get_user(handle)
        acct = ensure_stripe_account(user)
        url = app.config["GATEWAY"].onboarding_url(
            acct, return_url=url_for("stripe_return", handle=handle, _external=True),
            refresh_url=url_for("stripe_onboarding", handle=handle, _external=True))
        return redirect(url)

    @app.get("/u/<handle>/stripe/return")
    def stripe_return(handle):
        """Stripe の登録画面から戻ってきたところ。戻ってきただけでは完了とは限らないので状態を問い合わせる。"""
        user = get_user(handle)
        if not user["stripe_account"]:
            return redirect(url_for("stripe_onboarding", handle=handle))
        st = app.config["GATEWAY"].onboarding_status(user["stripe_account"])
        return page("Stripe 登録状況", """<h1>Stripe の登録状況</h1>
<table><tr><td>売上・紹介料の受け取り</td><td>{{ st.transfers }}</td></tr>
<tr><td>口座への出金</td><td>{{ st.payouts }}</td></tr></table>
{% if st.currently_due %}<p>まだ入力が必要な項目が {{ st.currently_due|length }} 件あります。
<a href="{{ url_for('stripe_onboarding', handle=u.handle) }}">続きを入力する</a></p>{% else %}<p>登録は完了しています。</p>{% endif %}""",
                    st=st, u=user)

    @app.post("/u/<handle>/items")
    def add_item(handle):
        user = get_user(handle)
        title = request.form.get("title", "").strip()
        ids = AffiliateIds(user["amazon_tag"], user["rakuten_id"], user["vc_sid"], user["vc_pid"])
        try:
            link = build_link(request.form.get("url", ""), ids)
        except LinkError as e:
            return page("商品の追加", "", error=str(e)), 400
        if not title:
            return page("商品の追加", "", error="商品名を入れてください"), 400
        db().execute("""INSERT INTO items (user_id, store, original_url, link_url, monetized, title, comment)
                        VALUES (?, ?, ?, ?, ?, ?, ?)""",
                     (user["id"], link.store, link.original_url, link.url, int(link.monetized), title,
                      request.form.get("comment", "").strip()))
        db().commit()
        return redirect(url_for("shop", handle=handle))

    @app.post("/u/<handle>/products")
    def add_product(handle):
        user = get_user(handle)
        try:
            price = int(request.form.get("price_yen", "0"))
            rate = int(request.form.get("referral_percent", "0"))
            sales.compute_split(price, rate, has_referrer=True)
        except (ValueError, sales.SaleError) as e:
            return page("商品の登録", "", error=str(e) or "価格と紹介料率は数字で入れてください"), 400
        title = request.form.get("title", "").strip()
        if not title:
            return page("商品の登録", "", error="商品名を入れてください"), 400
        ensure_stripe_account(user)
        db().execute("INSERT INTO products (user_id, title, price_yen, referral_percent) VALUES (?, ?, ?, ?)",
                     (user["id"], title, price, rate))
        db().commit()
        return redirect(url_for("shop", handle=handle))

    @app.get("/u/<handle>")
    def shop(handle):
        user = get_user(handle)
        items = db().execute("SELECT * FROM items WHERE user_id=? ORDER BY id DESC", (user["id"],)).fetchall()
        products = db().execute("SELECT * FROM products WHERE user_id=? ORDER BY id DESC", (user["id"],)).fetchall()
        return page(user["display_name"], """
<p class="pr">{{ pr }}</p>
<h1>{{ u.display_name }} のショップ</h1>
<h2>おすすめ商品</h2><ul>
{% for i in items %}<li>{% if i.monetized %}<span class="tag">PR</span> {% endif %}
<a href="{{ i.link_url }}" data-click="{{ i.id }}" rel="sponsored nofollow">{{ i.title }}</a>
<span class="muted">（{{ i.store }}・クリック {{ i.clicks }}）</span>{% if i.comment %}<br>{{ i.comment }}{% endif %}</li>
{% else %}<li class="muted">まだありません</li>{% endfor %}</ul>
{% if has_amazon %}<p class="muted">Amazonのアソシエイトとして、{{ u.display_name }}は適格販売により収入を得ています。</p>{% endif %}
<script>
// リンク先はASPが発行したURLのまま。クリック数は遷移を妨げずに別送する（リダイレクトしない）
document.addEventListener("click", function (e) {
  var a = e.target.closest("a[data-click]");
  if (a && navigator.sendBeacon) navigator.sendBeacon("/click/" + a.dataset.click);
});
</script>
<h2>{{ u.display_name }} の商品</h2><ul>
{% for p in products %}<li><a href="/p/{{ p.id }}">{{ p.title }}</a> {{ '{:,}'.format(p.price_yen) }}円
<span class="muted">紹介料 {{ p.referral_percent }}%・紹介用URL /p/{{ p.id }}?ref=あなたのID</span></li>
{% else %}<li class="muted">まだありません</li>{% endfor %}</ul>
<hr><h3>商品棚に追加（第三者の商品）</h3>
<form method="post" action="/u/{{ u.handle }}/items">
<label>商品URL（Amazon・楽天市場・Yahoo!ショッピング）<input name="url" required></label>
<label>商品名<input name="title" required></label>
<label>ひとこと<textarea name="comment"></textarea></label><button>追加</button></form>
<h3>自分の商品を登録</h3>
<form method="post" action="/u/{{ u.handle }}/products">
<label>商品名<input name="title" required></label>
<label>価格（円）<input name="price_yen" type="number" min="100" required></label>
<label>紹介料率（%・0〜50）<input name="referral_percent" type="number" min="0" max="50" value="10"></label>
<button>登録</button></form>
<p class="muted"><a href="/u/{{ u.handle }}/settings">設定</a></p>""", u=user, items=items, products=products, pr=PR_NOTICE,
                    has_amazon=any(i["store"] == "amazon" and i["monetized"] for i in items))

    @app.post("/click/<int:item_id>")
    def click(item_id):
        """クリック数の記録だけを行う。ストアへの遷移は、ページ上のASP発行URLへ直接行う。

        以前は /go/ID で302リダイレクトしていたが、Amazonのプログラムポリシー（リンク元を不明瞭にする
        リダイレクト・短縮リンクの禁止）と楽天のガイドライン（独自の短縮URL・リンク先の変更の禁止）に
        触れるおそれが高いため廃止した（2026-12-14）。"""
        db().execute("UPDATE items SET clicks = clicks + 1 WHERE id=?", (item_id,))
        db().commit()
        return ("", 204)

    @app.get("/p/<int:product_id>")
    def product(product_id):
        p = db().execute("""SELECT p.*, u.handle, u.display_name FROM products p JOIN users u ON u.id=p.user_id
                            WHERE p.id=?""", (product_id,)).fetchone()
        if p is None:
            abort(404)
        ref = request.args.get("ref", "")
        return page(p["title"], """
{% if ref %}<p class="pr">【PR】このページは {{ ref }} さんの紹介です。購入されると紹介者に紹介料が支払われます。</p>{% endif %}
<h1>{{ p.title }}</h1><p>{{ '{:,}'.format(p.price_yen) }}円（売主: {{ p.display_name }}）</p>
<form method="post" action="/p/{{ p.id }}/buy"><input type="hidden" name="ref" value="{{ ref }}">
<button>購入する（テスト）</button></form>""", p=p, ref=ref)

    @app.post("/p/<int:product_id>/buy")
    def buy(product_id):
        p = db().execute("""SELECT p.*, u.stripe_account, u.id AS seller_id FROM products p
                            JOIN users u ON u.id=p.user_id WHERE p.id=?""", (product_id,)).fetchone()
        if p is None:
            abort(404)
        ref_handle = request.form.get("ref", "").strip().lower()
        referrer = None
        if ref_handle:
            referrer = db().execute("SELECT * FROM users WHERE handle=?", (ref_handle,)).fetchone()
            if referrer is not None and referrer["id"] == p["seller_id"]:
                referrer = None   # 自分の商品を自分で紹介しても紹介料は出さない
        if referrer is not None and not referrer["stripe_account"]:
            ensure_stripe_account(referrer)
            referrer = db().execute("SELECT * FROM users WHERE id=?", (referrer["id"],)).fetchone()
        split = sales.compute_split(p["price_yen"], p["referral_percent"], referrer is not None)
        result = app.config["GATEWAY"].charge_and_transfer(
            split, p["stripe_account"], referrer["stripe_account"] if referrer else None, p["title"])
        db().execute("""INSERT INTO sales (product_id, referrer_id, price_yen, stripe_fee_yen, platform_fee_yen,
                        referral_yen, seller_yen, transfer_group, live, payment_intent, transfers_json)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                     (p["id"], referrer["id"] if referrer else None, split.price_yen, split.stripe_fee_yen,
                      split.platform_fee_yen, split.referral_yen, split.seller_yen,
                      result["transfer_group"], int(result["live"]), result.get("payment_intent"),
                      json.dumps(result["transfers"])))
        db().commit()
        return page("購入完了", """<h1>購入しました（{{ '本番ではない' }}テスト）</h1>
<table><tr><td>価格</td><td>{{ s.price_yen }}円</td></tr>
<tr><td>Stripe手数料（見積もり）</td><td>{{ s.stripe_fee_yen }}円</td></tr>
<tr><td>運営会社手数料</td><td>{{ s.platform_fee_yen }}円</td></tr>
<tr><td>紹介料</td><td>{{ s.referral_yen }}円</td></tr>
<tr><td>売主の受取</td><td>{{ s.seller_yen }}円</td></tr></table>
<p class="muted">送金: {{ r.transfers }} ／ {{ 'Stripeテストモード' if r.live else '計算のみ' }}</p>""", s=split, r=result)

    @app.post("/admin/sales/<int:sale_id>/refund")
    def refund_sale(sale_id):
        row = db().execute("""SELECT s.*, u.stripe_account AS seller_account FROM sales s
                              JOIN products p ON p.id=s.product_id JOIN users u ON u.id=p.user_id
                              WHERE s.id=?""", (sale_id,)).fetchone()
        if row is None:
            abort(404)
        if row["refunded"]:
            return page("返金", "", error="この注文は返金済みです"), 400
        split = sales.Split(row["price_yen"], row["stripe_fee_yen"], row["platform_fee_yen"],
                            row["referral_yen"], row["seller_yen"])
        plan = sales.plan_refund(split, app.config["REFUND_FEE_BEARER"])
        sale = {"payment_intent": row["payment_intent"], "transfers": json.loads(row["transfers_json"] or "[]")}
        result = app.config["GATEWAY"].refund(sale, plan, row["seller_account"])
        db().execute("""UPDATE sales SET refunded=1, refund_fee_bearer=?, seller_debit_yen=?, platform_loss_yen=?
                        WHERE id=?""", (plan.bearer, plan.seller_debit_yen, plan.platform_loss_yen, sale_id))
        db().commit()
        return page("返金", """<h1>返金しました（テスト）</h1>
<table><tr><td>購入者へ返金</td><td>{{ p.refund_yen }}円</td></tr>
<tr><td>売主への送金の取り消し</td><td>{{ p.reverse_seller_yen }}円</td></tr>
<tr><td>紹介者への送金の取り消し</td><td>{{ p.reverse_referral_yen }}円</td></tr>
<tr><td>戻らないStripe手数料の負担</td><td>{{ '売主' if p.bearer == 'seller' else '運営会社' }}</td></tr>
<tr><td>売主からの追加引き落とし</td><td>{{ p.seller_debit_yen }}円</td></tr>
<tr><td>運営会社の赤字</td><td>{{ p.platform_loss_yen }}円</td></tr></table>
<p class="muted">{{ 'Stripeテストモード' if r.live else '計算のみ' }}</p><p><a href="/admin">戻る</a></p>""", p=plan, r=result)

    @app.route("/admin", methods=["GET", "POST"])
    def admin():
        message = error = None
        if request.method == "POST" and request.form.get("action") == "import":
            try:
                message = f"{import_conversions(db(), request.form.get('csv', ''))}件を取り込みました"
            except (ledger.LedgerError, KeyError, ValueError) as e:
                error = f"取り込みに失敗しました: {e}"
        elif request.method == "POST" and request.form.get("action") == "payout":
            lines, fee = ledger.build_payout_batch(db(), date.today())
            return page("振込データ", """<h1>振込データ</h1><p>{{ n }}件・合計 {{ total }}円・振込手数料（運営会社負担）{{ fee }}円</p>
<pre>{{ csv }}</pre><p><a href="/admin">戻る</a></p>""", n=len(lines), total=sum(l.amount_yen for l in lines),
                        fee=fee, csv=ledger.payout_csv(lines))
        rows = db().execute("""SELECT u.handle, c.asp, c.asp_order_id, c.commission_yen, c.user_share_yen,
                               c.operator_share_yen, c.status FROM conversions c JOIN users u ON u.id=c.user_id
                               ORDER BY c.id DESC LIMIT 200""").fetchall()
        sales_rows = db().execute("""SELECT s.id, p.title, s.price_yen, s.seller_yen, s.referral_yen, s.refunded,
                                     s.refund_fee_bearer, s.platform_loss_yen, s.seller_debit_yen
                                     FROM sales s JOIN products p ON p.id=s.product_id
                                     ORDER BY s.id DESC LIMIT 100""").fetchall()
        return page("運営画面", """<h1>販売（自分の商品）</h1>
<p class="muted">返金時に戻らないStripe手数料の負担: {{ '売主' if bearer == 'seller' else '運営会社' }}（設定 ANYLINK_REFUND_FEE_BEARER）</p>
<table border="1" cellpadding="4"><tr><th>#</th><th>商品</th><th>価格</th><th>売主</th><th>紹介料</th><th>返金</th></tr>
{% for s in sales_rows %}<tr><td>{{ s.id }}</td><td>{{ s.title }}</td><td>{{ s.price_yen }}</td><td>{{ s.seller_yen }}</td>
<td>{{ s.referral_yen }}</td><td>{% if s.refunded %}返金済み（{{ '売主' if s.refund_fee_bearer == 'seller' else '運営' }}負担）
{% else %}<form method="post" action="/admin/sales/{{ s.id }}/refund"><button>全額返金</button></form>{% endif %}</td></tr>{% endfor %}</table>
<h1>報酬台帳</h1>{% if message %}<p>{{ message }}</p>{% endif %}
<p class="muted">運営会社が承諾を得て一括受領する案件（バリューコマース・A8.netなど）の成果を、ASPの成果CSVから取り込みます。
列: asp,asp_order_id,handle,commission_yen,status,occurred_on（commission_yen は税抜の報酬額。利用者分はその80%。status は pending/approved/received/reversed）</p>
<form method="post"><input type="hidden" name="action" value="import"><textarea name="csv" rows="6"></textarea>
<button>取り込む</button></form>
<form method="post"><input type="hidden" name="action" value="payout">
<button>入金済みの分で振込データを作る（{{ min }}円以上）</button></form>
<table border="1" cellpadding="4"><tr><th>利用者</th><th>ASP</th><th>注文</th><th>報酬</th><th>利用者80%</th><th>運営20%</th><th>状態</th></tr>
{% for r in rows %}<tr><td>{{ r.handle }}</td><td>{{ r.asp }}</td><td>{{ r.asp_order_id }}</td><td>{{ r.commission_yen }}</td>
<td>{{ r.user_share_yen }}</td><td>{{ r.operator_share_yen }}</td><td>{{ r.status }}</td></tr>{% endfor %}</table>""",
                    error=error, message=message, rows=rows, min=ledger.MIN_PAYOUT_YEN,
                    sales_rows=sales_rows, bearer=app.config["REFUND_FEE_BEARER"])

    return app


STATUS_PATH = ["pending", "approved", "received"]


def import_conversions(conn, text: str) -> int:
    """ASPの成果CSVを取り込む。既にある注文は状態だけ進める。"""
    count = 0
    for row in csv.DictReader(io.StringIO(text.strip())):
        asp, order = row["asp"].strip(), row["asp_order_id"].strip()
        target = row["status"].strip()
        existing = conn.execute("SELECT status FROM conversions WHERE asp=? AND asp_order_id=?",
                                (asp, order)).fetchone()
        if existing is None:
            user = conn.execute("SELECT id FROM users WHERE handle=?", (row["handle"].strip(),)).fetchone()
            if user is None:
                raise ledger.LedgerError(f"利用者が見つかりません: {row['handle']}")
            ledger.record_conversion(conn, user["id"], asp, order, int(row["commission_yen"]),
                                     date.fromisoformat(row["occurred_on"].strip()))
            current = "pending"
        else:
            current = existing["status"]
        if target == "reversed":
            if current != "reversed":
                ledger.set_status(conn, asp, order, "reversed")
        elif target in STATUS_PATH and current in STATUS_PATH:
            for step in STATUS_PATH[STATUS_PATH.index(current) + 1: STATUS_PATH.index(target) + 1]:
                ledger.set_status(conn, asp, order, step)
        elif target != current:
            raise ledger.LedgerError(f"{order}: {current} から {target} には変えられません")
        count += 1
    return count


if __name__ == "__main__":
    create_app().run(debug=False, port=int(os.environ.get("PORT", "5000")))
