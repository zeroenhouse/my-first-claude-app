"""ANYLINK ベースサイト。

利用者は自分のアフィリエイトIDを登録し、商品URLを貼るだけで自分の商品棚（/u/ID）を作れる。
自分の商品も出品でき、他の利用者の紹介で売れると紹介料が自動で分かれる（Stripe Connect）。

本番公開の前に必要なもの（このコードの外）:
  - 本番の SECRET_KEY（環境変数 ANYLINK_SECRET_KEY）と HTTPS
  - 利用規約・プライバシーポリシー・特定商取引法の表示の確定（弁護士の確認）
  - 本番の Stripe キー（このコードはテストキー以外を拒否する）
"""

from __future__ import annotations

import csv
import io
import json
import os
import re
import secrets
import time
from datetime import date
from functools import wraps

from flask import Flask, abort, flash, g, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

from . import ledger, sales
from .db import connect
from .linkgen import AffiliateIds, LinkError, build_link

HANDLE_RE = re.compile(r"^[a-z0-9_]{3,20}$")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
RESERVED_HANDLES = {"admin", "me", "login", "logout", "signup", "terms", "privacy", "tokushoho",
                    "disclosure", "static", "api", "help", "support", "anylink"}
MIN_PASSWORD = 10
PR_NOTICE = ("【PR】このページには広告（アフィリエイトリンク）が含まれます。"
             "リンク先で購入されると、紹介者に報酬が支払われることがあります。")
STORE_LABELS = {"amazon": "Amazon", "rakuten": "楽天市場", "yahoo": "Yahoo!ショッピング", "other": "その他"}
LOGIN_MAX_FAILURES = 10          # この回数失敗したら、一定時間そのIDでのログインを止める
LOGIN_LOCK_SECONDS = 15 * 60
BANK_FIELDS = (("bank_code", "銀行コード", 4), ("branch_code", "支店コード", 3), ("account_number", "口座番号", 7))


def create_app(db_path: str | None = None, gateway=None, refund_fee_bearer: str | None = None,
               admin_handles: tuple[str, ...] | None = None, secret_key: str | None = None,
               csrf: bool = True) -> Flask:
    app = Flask(__name__)
    production = os.environ.get("ANYLINK_ENV") == "production"
    key = secret_key or os.environ.get("ANYLINK_SECRET_KEY")
    if not key:
        if production:
            raise RuntimeError("本番では ANYLINK_SECRET_KEY を設定してください")
        key = secrets.token_hex(32)    # 開発用。再起動するとログインが切れる
    if admin_handles is None:
        admin_handles = tuple(h.strip().lower() for h in os.environ.get("ANYLINK_ADMIN_HANDLES", "").split(",")
                              if h.strip())
    app.config.update(
        SECRET_KEY=key,
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        SESSION_COOKIE_SECURE=production,
        MAX_CONTENT_LENGTH=1024 * 1024,
        CSRF=csrf,
        DB_PATH=db_path or os.environ.get("ANYLINK_DB", "anylink.sqlite3"),
        GATEWAY=gateway or sales.gateway_from_env(),
        ADMIN_HANDLES=set(admin_handles),
        OPERATOR=_operator_from_env(),
    )
    # 返金時に戻らない Stripe 手数料の負担者。platform（初期値）/ seller。環境変数 ANYLINK_REFUND_FEE_BEARER でも指定できる
    bearer = refund_fee_bearer or sales.refund_fee_bearer_from_env()
    if bearer not in sales.REFUND_FEE_BEARERS:
        raise sales.SaleError(f"返金手数料の負担者が不正です: {bearer}")
    app.config["REFUND_FEE_BEARER"] = bearer
    login_failures: dict[str, list[float]] = {}

    # --- DB ---------------------------------------------------------------

    def db():
        if "db" not in g:
            g.db = connect(app.config["DB_PATH"])
        return g.db

    @app.teardown_appcontext
    def close_db(_exc):
        conn = g.pop("db", None)
        if conn is not None:
            conn.close()

    # --- ログイン・CSRF・ヘッダー ------------------------------------------------

    def current_user():
        if "user" not in g:
            uid = session.get("uid")
            g.user = db().execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone() if uid else None
        return g.user

    def is_admin(user) -> bool:
        return user is not None and user["handle"] in app.config["ADMIN_HANDLES"]

    def login_required(view):
        @wraps(view)
        def wrapped(*a, **kw):
            if current_user() is None:
                return redirect(url_for("login", next=request.path))
            return view(*a, **kw)
        return wrapped

    def admin_required(view):
        @wraps(view)
        def wrapped(*a, **kw):
            if current_user() is None:
                return redirect(url_for("login", next=request.path))
            if not is_admin(current_user()):
                abort(403)
            return view(*a, **kw)
        return wrapped

    def csrf_token() -> str:
        if "csrf" not in session:
            session["csrf"] = secrets.token_urlsafe(32)
        return session["csrf"]

    csrf_exempt = {"click", "static"}   # click は sendBeacon からの記録だけ（クリック数の加算のみ）

    @app.before_request
    def check_csrf():
        if request.method == "POST" and app.config["CSRF"] and request.endpoint not in csrf_exempt:
            sent = request.form.get("csrf_token", "")
            if not sent or not secrets.compare_digest(sent, session.get("csrf", "")):
                abort(400, "csrf")

    def log_in(user):
        session.clear()
        session["uid"] = user["id"]
        session.permanent = True

    @app.context_processor
    def inject():
        user = current_user()
        return {"me": user, "is_admin": is_admin(user), "csrf_token": csrf_token,
                "live": app.config["GATEWAY"].live, "store_labels": STORE_LABELS,
                "operator": app.config["OPERATOR"]}

    @app.template_filter("yen")
    def yen(v):
        return f"{int(v or 0):,}円"

    @app.after_request
    def security_headers(resp):
        h = resp.headers
        h.setdefault("X-Content-Type-Options", "nosniff")
        h.setdefault("X-Frame-Options", "DENY")
        h.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
        h.setdefault("Content-Security-Policy",
                     "default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; "
                     "frame-ancestors 'none'; base-uri 'self'; object-src 'none'")
        if production:
            h.setdefault("Strict-Transport-Security", "max-age=31536000; includeSubDomains")
        return resp

    @app.errorhandler(400)
    @app.errorhandler(403)
    @app.errorhandler(404)
    @app.errorhandler(405)
    def http_error(e):
        messages = {400: "リクエストが正しくありません", 403: "この操作は許可されていません",
                    404: "ページが見つかりません", 405: "この方法では操作できません"}
        msg = messages[e.code]
        if e.code == 400 and e.description == "csrf":
            msg = "フォームの有効期限が切れました。ページを読み込み直してから、もう一度お試しください。"
        return render_template("error.html", code=e.code, message=msg), e.code

    # --- 公開ページ ---------------------------------------------------------

    @app.get("/")
    def index():
        shops = db().execute("""SELECT u.handle, u.display_name, COUNT(i.id) AS n FROM users u
                                JOIN items i ON i.user_id=u.id GROUP BY u.id ORDER BY n DESC, u.id LIMIT 12""").fetchall()
        return render_template("index.html", shops=shops)

    @app.get("/healthz")
    def healthz():
        db().execute("SELECT 1")
        return {"ok": True}

    @app.get("/terms")
    def terms():
        return render_template("terms.html")

    @app.get("/privacy")
    def privacy():
        return render_template("privacy.html")

    @app.get("/tokushoho")
    def tokushoho():
        return render_template("tokushoho.html")

    @app.get("/disclosure")
    def disclosure():
        return render_template("disclosure.html", pr=PR_NOTICE)

    @app.get("/u/<handle>")
    def shop(handle):
        user = db().execute("SELECT * FROM users WHERE handle=?", (handle.lower(),)).fetchone()
        if user is None:
            abort(404)
        items = db().execute("SELECT * FROM items WHERE user_id=? ORDER BY id DESC", (user["id"],)).fetchall()
        products = db().execute("SELECT * FROM products WHERE user_id=? AND active=1 ORDER BY id DESC",
                                (user["id"],)).fetchall()
        me = current_user()
        return render_template("shop.html", u=user, items=items, products=products, pr=PR_NOTICE,
                               has_amazon=any(i["store"] == "amazon" and i["monetized"] for i in items),
                               is_owner=me is not None and me["id"] == user["id"])

    @app.post("/click/<int:item_id>")
    def click(item_id):
        """クリック数の記録だけを行う。ストアへの遷移は、ページ上のASP発行URLへ直接行う。

        以前は /go/ID で302リダイレクトしていたが、Amazonのプログラムポリシー（リンク元を不明瞭にする
        リダイレクト・短縮リンクの禁止）と楽天のガイドライン（独自の短縮URL・リンク先の変更の禁止）に
        触れるおそれが高いため廃止した（2026-12-14）。"""
        db().execute("UPDATE items SET clicks = clicks + 1 WHERE id=?", (item_id,))
        db().commit()
        return ("", 204)

    def load_product(product_id):
        p = db().execute("""SELECT p.*, u.handle, u.display_name, u.stripe_account, u.id AS seller_id
                            FROM products p JOIN users u ON u.id=p.user_id WHERE p.id=?""",
                         (product_id,)).fetchone()
        if p is None or not p["active"]:
            abort(404)
        return p

    @app.get("/p/<int:product_id>")
    def product(product_id):
        p = load_product(product_id)
        ref = request.args.get("ref", "").strip().lower()
        referrer = None
        if ref:
            referrer = db().execute("SELECT id, handle, display_name FROM users WHERE handle=?", (ref,)).fetchone()
            if referrer is not None and referrer["id"] == p["seller_id"]:
                referrer = None
        return render_template("product.html", p=p, referrer=referrer,
                               split=sales.compute_split(p["price_yen"], p["referral_percent"], True))

    @app.post("/p/<int:product_id>/buy")
    def buy(product_id):
        p = load_product(product_id)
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
        return render_template("bought.html", p=p, s=split, r=result)

    # --- 登録・ログイン -------------------------------------------------------

    @app.route("/signup", methods=["GET", "POST"])
    def signup():
        form = request.form
        if request.method == "GET":
            return render_template("signup.html", errors=[], form={})
        handle = form.get("handle", "").strip().lower()
        name = form.get("display_name", "").strip()
        email = form.get("email", "").strip().lower()
        password = form.get("password", "")
        errors = []
        if not HANDLE_RE.match(handle) or handle in RESERVED_HANDLES:
            errors.append("IDは半角英小文字・数字・_ の3〜20字で入れてください（一部使えない語があります）")
        if not name or len(name) > 40:
            errors.append("表示名を40字以内で入れてください")
        if not EMAIL_RE.match(email):
            errors.append("メールアドレスを確認してください")
        if len(password) < MIN_PASSWORD:
            errors.append(f"パスワードは{MIN_PASSWORD}字以上にしてください")
        if form.get("agree") != "1":
            errors.append("利用規約とプライバシーポリシーへの同意が必要です")
        if not errors and db().execute("SELECT 1 FROM users WHERE handle=? OR lower(email)=?",
                                       (handle, email)).fetchone():
            errors.append("そのIDかメールアドレスは使われています")
        if errors:
            return render_template("signup.html", errors=errors, form=form), 400
        cur = db().execute("INSERT INTO users (handle, display_name, email, password_hash) VALUES (?, ?, ?, ?)",
                           (handle, name, email, generate_password_hash(password)))
        db().commit()
        log_in(db().execute("SELECT * FROM users WHERE id=?", (cur.lastrowid,)).fetchone())
        flash("登録しました。まずは各ASPで取得したIDを登録しましょう。")
        return redirect(url_for("settings"))

    @app.route("/login", methods=["GET", "POST"])
    def login():
        nxt = request.values.get("next", "")
        if not nxt.startswith("/") or nxt.startswith("//") or "\\" in nxt:
            nxt = url_for("dashboard")
        if request.method == "GET":
            return render_template("login.html", error=None, next=nxt)
        ident = request.form.get("login", "").strip().lower()
        now = time.time()
        fails = [t for t in login_failures.get(ident, []) if now - t < LOGIN_LOCK_SECONDS]
        login_failures[ident] = fails
        if len(fails) >= LOGIN_MAX_FAILURES:
            return render_template("login.html", error="失敗が続いたため、しばらくログインできません。15分ほど待ってからお試しください。",
                                   next=nxt), 429
        user = db().execute("SELECT * FROM users WHERE handle=? OR lower(email)=?", (ident, ident)).fetchone()
        if user is None or not user["password_hash"] or \
                not check_password_hash(user["password_hash"], request.form.get("password", "")):
            fails.append(now)
            return render_template("login.html", error="IDまたはパスワードが違います", next=nxt), 400
        login_failures.pop(ident, None)
        log_in(user)
        return redirect(nxt)

    @app.post("/logout")
    def logout():
        session.clear()
        return redirect(url_for("index"))

    # --- マイページ -----------------------------------------------------------

    @app.get("/me")
    @login_required
    def dashboard():
        user = current_user()
        items = db().execute("SELECT * FROM items WHERE user_id=? ORDER BY id DESC", (user["id"],)).fetchall()
        products = db().execute("SELECT * FROM products WHERE user_id=? AND active=1 ORDER BY id DESC",
                                (user["id"],)).fetchall()
        sold = db().execute("""SELECT s.*, p.title FROM sales s JOIN products p ON p.id=s.product_id
                               WHERE p.user_id=? ORDER BY s.id DESC LIMIT 50""", (user["id"],)).fetchall()
        referred = db().execute("""SELECT s.*, p.title FROM sales s JOIN products p ON p.id=s.product_id
                                   WHERE s.referrer_id=? ORDER BY s.id DESC LIMIT 50""", (user["id"],)).fetchall()
        totals = {
            "seller": sum(s["seller_yen"] for s in sold if not s["refunded"]),
            "referral": sum(s["referral_yen"] for s in referred if not s["refunded"]),
            "clicks": sum(i["clicks"] for i in items),
        }
        missing_ids = [label for label, v in (("Amazon", user["amazon_tag"]), ("楽天", user["rakuten_id"]),
                                              ("バリューコマース", user["vc_sid"])) if not v]
        return render_template("dashboard.html", u=user, items=items, products=products, sold=sold,
                               referred=referred, totals=totals, balances=ledger.balances(db(), user["id"]),
                               missing_ids=missing_ids, min_payout=ledger.MIN_PAYOUT_YEN)

    @app.route("/me/settings", methods=["GET", "POST"])
    @login_required
    def settings():
        user = current_user()
        if request.method == "GET":
            return render_template("settings.html", u=user, errors=[])
        f = {k: (request.form.get(k) or "").strip() or None for k in (
            "amazon_tag", "rakuten_id", "vc_sid", "vc_pid", "bank_code", "branch_code",
            "account_type", "account_number", "account_holder_kana")}
        name = (request.form.get("display_name") or user["display_name"]).strip()
        errors = AffiliateIds(f["amazon_tag"], f["rakuten_id"], f["vc_sid"], f["vc_pid"]).validate()
        if not name or len(name) > 40:
            errors.append("表示名を40字以内で入れてください")
        if f["account_type"] not in (None, "普通", "当座"):
            errors.append("預金種目は「普通」か「当座」を選んでください")
        for key, label, digits in BANK_FIELDS:
            if f[key] and not re.fullmatch(rf"\d{{{digits}}}", f[key]):
                errors.append(f"{label}は半角数字{digits}桁です")
        if errors:
            return render_template("settings.html", u={**dict(user), **f, "display_name": name}, errors=errors), 400
        db().execute("""UPDATE users SET display_name=?, amazon_tag=?, rakuten_id=?, vc_sid=?, vc_pid=?,
                        bank_code=?, branch_code=?, account_type=?, account_number=?, account_holder_kana=?
                        WHERE id=?""", (name, *f.values(), user["id"]))
        db().commit()
        flash("設定を保存しました")
        return redirect(url_for("dashboard"))

    def ensure_stripe_account(user):
        if user["stripe_account"]:
            return user["stripe_account"]
        acct = app.config["GATEWAY"].create_connected_account(user["email"])
        db().execute("UPDATE users SET stripe_account=? WHERE id=?", (acct, user["id"]))
        db().commit()
        return acct

    @app.get("/me/stripe")
    @login_required
    def stripe_onboarding():
        """Stripe の登録画面（Account Links）へ送る。リンクは約5分・1回限りなので毎回作り直す。"""
        acct = ensure_stripe_account(current_user())
        url = app.config["GATEWAY"].onboarding_url(
            acct, return_url=url_for("stripe_return", _external=True),
            refresh_url=url_for("stripe_onboarding", _external=True))
        return redirect(url)

    @app.get("/me/stripe/return")
    @login_required
    def stripe_return():
        """Stripe の登録画面から戻ってきたところ。戻ってきただけでは完了とは限らないので状態を問い合わせる。"""
        user = current_user()
        if not user["stripe_account"]:
            return redirect(url_for("stripe_onboarding"))
        st = app.config["GATEWAY"].onboarding_status(user["stripe_account"])
        return render_template("stripe_status.html", st=st)

    @app.post("/me/items")
    @login_required
    def add_item():
        user = current_user()
        title = request.form.get("title", "").strip()
        ids = AffiliateIds(user["amazon_tag"], user["rakuten_id"], user["vc_sid"], user["vc_pid"])
        try:
            link = build_link(request.form.get("url", ""), ids)
        except LinkError as e:
            flash(str(e), "error")
            return redirect(url_for("dashboard", _anchor="add-item"), 303)
        if not title or len(title) > 100:
            flash("商品名を100字以内で入れてください", "error")
            return redirect(url_for("dashboard", _anchor="add-item"), 303)
        db().execute("""INSERT INTO items (user_id, store, original_url, link_url, monetized, title, comment)
                        VALUES (?, ?, ?, ?, ?, ?, ?)""",
                     (user["id"], link.store, link.original_url, link.url, int(link.monetized), title,
                      request.form.get("comment", "").strip()[:500]))
        db().commit()
        flash(f"「{title}」を商品棚に追加しました" + ("" if link.monetized else f"（{link.note}）"),
              "ok" if link.monetized else "warn")
        return redirect(url_for("dashboard"), 303)

    @app.post("/me/items/<int:item_id>/delete")
    @login_required
    def delete_item(item_id):
        cur = db().execute("DELETE FROM items WHERE id=? AND user_id=?", (item_id, current_user()["id"]))
        db().commit()
        if cur.rowcount == 0:
            abort(404)
        flash("商品棚から削除しました")
        return redirect(url_for("dashboard"), 303)

    @app.post("/me/products")
    @login_required
    def add_product():
        user = current_user()
        try:
            price = int(request.form.get("price_yen", "0"))
            rate = int(request.form.get("referral_percent", "0"))
            sales.compute_split(price, rate, has_referrer=True)
        except (ValueError, sales.SaleError) as e:
            flash(str(e) if isinstance(e, sales.SaleError) else "価格と紹介料率は数字で入れてください", "error")
            return redirect(url_for("dashboard", _anchor="add-product"), 303)
        title = request.form.get("title", "").strip()
        if not title or len(title) > 100:
            flash("商品名を100字以内で入れてください", "error")
            return redirect(url_for("dashboard", _anchor="add-product"), 303)
        ensure_stripe_account(user)
        db().execute("""INSERT INTO products (user_id, title, price_yen, referral_percent, description)
                        VALUES (?, ?, ?, ?, ?)""",
                     (user["id"], title, price, rate, request.form.get("description", "").strip()[:2000]))
        db().commit()
        flash(f"「{title}」を出品しました")
        return redirect(url_for("dashboard"), 303)

    @app.post("/me/products/<int:product_id>/delete")
    @login_required
    def delete_product(product_id):
        cur = db().execute("UPDATE products SET active=0 WHERE id=? AND user_id=?",
                           (product_id, current_user()["id"]))
        db().commit()
        if cur.rowcount == 0:
            abort(404)
        flash("販売を停止しました")
        return redirect(url_for("dashboard"), 303)

    # --- 運営画面 -------------------------------------------------------------

    @app.post("/admin/sales/<int:sale_id>/refund")
    @admin_required
    def refund_sale(sale_id):
        row = db().execute("""SELECT s.*, u.stripe_account AS seller_account FROM sales s
                              JOIN products p ON p.id=s.product_id JOIN users u ON u.id=p.user_id
                              WHERE s.id=?""", (sale_id,)).fetchone()
        if row is None:
            abort(404)
        if row["refunded"]:
            return render_template("error.html", code=400, message="この注文は返金済みです"), 400
        split = sales.Split(row["price_yen"], row["stripe_fee_yen"], row["platform_fee_yen"],
                            row["referral_yen"], row["seller_yen"])
        plan = sales.plan_refund(split, app.config["REFUND_FEE_BEARER"])
        sale = {"payment_intent": row["payment_intent"], "transfers": json.loads(row["transfers_json"] or "[]")}
        result = app.config["GATEWAY"].refund(sale, plan, row["seller_account"])
        db().execute("""UPDATE sales SET refunded=1, refund_fee_bearer=?, seller_debit_yen=?, platform_loss_yen=?
                        WHERE id=?""", (plan.bearer, plan.seller_debit_yen, plan.platform_loss_yen, sale_id))
        db().commit()
        return render_template("refunded.html", p=plan, r=result)

    @app.route("/admin", methods=["GET", "POST"])
    @admin_required
    def admin():
        message = error = None
        if request.method == "POST" and request.form.get("action") == "import":
            try:
                message = f"{import_conversions(db(), request.form.get('csv', ''))}件を取り込みました"
            except (ledger.LedgerError, KeyError, ValueError) as e:
                error = f"取り込みに失敗しました: {e}"
        elif request.method == "POST" and request.form.get("action") == "payout":
            lines, fee = ledger.build_payout_batch(db(), date.today())
            return render_template("payout.html", n=len(lines), total=sum(l.amount_yen for l in lines),
                                   fee=fee, csv=ledger.payout_csv(lines))
        rows = db().execute("""SELECT u.handle, c.asp, c.asp_order_id, c.commission_yen, c.user_share_yen,
                               c.operator_share_yen, c.status FROM conversions c JOIN users u ON u.id=c.user_id
                               ORDER BY c.id DESC LIMIT 200""").fetchall()
        sales_rows = db().execute("""SELECT s.id, p.title, s.price_yen, s.seller_yen, s.referral_yen, s.refunded,
                                     s.refund_fee_bearer, s.platform_loss_yen, s.seller_debit_yen
                                     FROM sales s JOIN products p ON p.id=s.product_id
                                     ORDER BY s.id DESC LIMIT 100""").fetchall()
        stats = db().execute("""SELECT (SELECT COUNT(*) FROM users) AS users, (SELECT COUNT(*) FROM items) AS items,
                                (SELECT COUNT(*) FROM products WHERE active=1) AS products,
                                (SELECT COUNT(*) FROM sales) AS sales,
                                (SELECT COALESCE(SUM(platform_fee_yen),0) FROM sales WHERE refunded=0) AS fee
                             """).fetchone()
        return render_template("admin.html", error=error, message=message, rows=rows, min=ledger.MIN_PAYOUT_YEN,
                               sales_rows=sales_rows, bearer=app.config["REFUND_FEE_BEARER"],
                               stats=stats), (400 if error else 200)

    return app


def _operator_from_env() -> dict:
    """特定商取引法の表示などに使う運営者情報（環境変数 ANYLINK_OPERATOR_*）。未設定は「（未設定）」と出す。"""
    keys = ("name", "representative", "address", "phone", "email")
    return {k: os.environ.get(f"ANYLINK_OPERATOR_{k.upper()}", "") for k in keys}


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
