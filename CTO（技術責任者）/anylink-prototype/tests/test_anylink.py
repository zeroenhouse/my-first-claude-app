from datetime import date
from urllib.parse import parse_qs, unquote, urlparse

import pytest

from anylink import ledger, sales
from anylink.app import create_app, import_conversions
from anylink.db import connect
from anylink.mailer import MemoryMailer, OutboxMailer
from anylink.linkgen import AffiliateIds, LinkError, build_link

IDS = AffiliateIds(amazon_tag="taro-22", rakuten_id="1a2b3c4d.5e6f7a8b.1a2b3c4d.5e6f7a8b",
                   vc_sid="3000001", vc_pid="890000001")


# --- リンク生成 -------------------------------------------------------------

def test_amazon_link_uses_users_own_tag_and_drops_other_tags():
    url = "https://www.amazon.co.jp/%E5%95%86%E5%93%81/dp/B0ABCDEFGH/ref=sr_1_1?tag=someone-22&th=1"
    link = build_link(url, IDS)
    assert link.store == "amazon" and link.monetized
    assert link.url == "https://www.amazon.co.jp/dp/B0ABCDEFGH?tag=taro-22"


def test_amazon_without_tag_returns_plain_link_and_says_so():
    link = build_link("https://www.amazon.co.jp/gp/product/B0ABCDEFGH", AffiliateIds())
    assert not link.monetized
    assert link.url == "https://www.amazon.co.jp/dp/B0ABCDEFGH"
    assert "未登録" in link.note


def test_amazon_url_without_asin_is_rejected():
    with pytest.raises(LinkError):
        build_link("https://www.amazon.co.jp/s?k=coffee", IDS)


def test_rakuten_link_wraps_clean_item_url():
    url = "https://item.rakuten.co.jp/shop/item-123/?scid=af_pc_etc&sc2id=abc"
    link = build_link(url, IDS)
    assert link.monetized
    assert link.url.startswith("https://hb.afl.rakuten.co.jp/hgc/1a2b3c4d.5e6f7a8b.1a2b3c4d.5e6f7a8b/?pc=")
    pc = parse_qs(urlparse(link.url).query)["pc"][0]
    assert unquote(pc) == "https://item.rakuten.co.jp/shop/item-123/?scid=af_pc_etc"


def test_yahoo_link_goes_through_valuecommerce():
    link = build_link("https://store.shopping.yahoo.co.jp/shop/item.html", IDS)
    q = parse_qs(urlparse(link.url).query)
    assert link.url.startswith("https://ck.jp.ap.valuecommerce.com/servlet/referral?")
    assert q["sid"] == ["3000001"] and q["pid"] == ["890000001"]
    assert q["vc_url"] == ["https://store.shopping.yahoo.co.jp/shop/item.html"]


def test_unknown_store_is_never_shown_as_monetized():
    link = build_link("https://example.com/item/1", IDS)
    assert link.store == "other" and not link.monetized and link.url == "https://example.com/item/1"


@pytest.mark.parametrize("bad", ["javascript:alert(1)", "ftp://x/y", "not a url"])
def test_non_http_urls_are_rejected(bad):
    with pytest.raises(LinkError):
        build_link(bad, IDS)


def test_id_validation():
    errors = AffiliateIds(amazon_tag="taro", rakuten_id="xyz", vc_sid="1").validate()
    assert len(errors) == 3
    assert IDS.validate() == []


# --- 報酬台帳 ---------------------------------------------------------------

@pytest.fixture
def conn(tmp_path):
    c = connect(str(tmp_path / "t.sqlite3"))
    c.execute("""INSERT INTO users (handle, display_name, email, bank_code, branch_code, account_type,
                 account_number, account_holder_kana) VALUES
                 ('hanako','花子','h@example.com','0310','101','普通','1234567','ﾊﾅｺ'),
                 ('jiro','次郎','j@example.com','0310','101','普通','7654321','ｼﾞﾛｳ')""")
    c.commit()
    yield c
    c.close()


def test_split_rounds_user_share_down():
    assert ledger.split(1000) == (800, 200)
    assert ledger.split(999) == (799, 200)
    assert ledger.split(1) == (0, 1)


def test_status_transitions(conn):
    ledger.record_conversion(conn, 1, "vc", "o1", 1000, date(2026, 12, 1))
    ledger.set_status(conn, "vc", "o1", "approved")
    with pytest.raises(ledger.LedgerError):
        ledger.set_status(conn, "vc", "o1", "paid")      # 入金前には払わない
    ledger.set_status(conn, "vc", "o1", "received")
    with pytest.raises(ledger.LedgerError):
        ledger.set_status(conn, "vc", "o1", "reversed")  # 入金後の否認は別処理（未実装）


def test_payout_only_received_and_over_minimum(conn):
    csv_text = """asp,asp_order_id,handle,commission_yen,status,occurred_on
vc,o1,hanako,3000,received,2026-10-01
vc,o2,hanako,1000,received,2026-10-02
vc,o3,hanako,5000,approved,2026-10-03
vc,o4,jiro,2000,received,2026-10-01
vc,o5,jiro,4000,reversed,2026-10-01"""
    assert import_conversions(conn, csv_text) == 5
    lines, fee = ledger.build_payout_batch(conn, date(2026, 12, 25))
    # 花子: 入金済み 3000+1000 の80% = 3200円 → 振込。次郎: 1600円 → 最低額未満で繰り越し
    assert [(l.account_holder_kana, l.amount_yen) for l in lines] == [("ﾊﾅｺ", 3200)]
    assert fee == ledger.TRANSFER_FEE_YEN
    assert ledger.balances(conn, 1)["paid"] == 3200
    assert ledger.balances(conn, 1)["approved"] == 4000
    assert ledger.balances(conn, 2)["received"] == 1600
    assert ledger.balances(conn, 2)["reversed"] == 3200
    assert "ﾊﾅｺ,3200" in ledger.payout_csv(lines)
    # 2回目は二重払いしない
    assert ledger.build_payout_batch(conn, date(2026, 12, 26))[0] == []


def test_import_advances_existing_orders(conn):
    import_conversions(conn, "asp,asp_order_id,handle,commission_yen,status,occurred_on\nvc,o1,hanako,1000,pending,2026-10-01")
    import_conversions(conn, "asp,asp_order_id,handle,commission_yen,status,occurred_on\nvc,o1,hanako,1000,received,2026-10-01")
    assert ledger.balances(conn, 1)["received"] == 800


# --- 自分の商品の販売 ----------------------------------------------------------

def test_sale_split_with_referrer():
    s = sales.compute_split(5000, 10, has_referrer=True)
    assert (s.stripe_fee_yen, s.platform_fee_yen, s.referral_yen, s.seller_yen) == (198, 250, 500, 4052)
    assert s.stripe_fee_yen + s.platform_fee_yen + s.referral_yen + s.seller_yen == 5000


def test_stripe_fee_matches_test_mode_measurements():
    # 2026-12-13 Stripeテストモードの実測値（手数料＋消費税）
    assert sales.compute_split(5000, 0, False).stripe_fee_yen == 198
    assert sales.compute_split(1500, 0, False).stripe_fee_yen == 59


def test_sale_split_without_referrer_gives_referral_to_nobody():
    s = sales.compute_split(5000, 10, has_referrer=False)
    assert s.referral_yen == 0 and s.seller_yen == 4552


@pytest.mark.parametrize("price,rate", [(50, 10), (1000, 60), (1000, -1)])
def test_sale_split_rejects_bad_input(price, rate):
    with pytest.raises(sales.SaleError):
        sales.compute_split(price, rate, True)


def test_live_keys_are_refused():
    with pytest.raises(sales.SaleError):
        sales.StripeTestGateway("sk_live_xxx")


# --- 画面の一連の流れ ---------------------------------------------------------

PASSWORD = "correct-horse-1"


@pytest.fixture
def app(tmp_path):
    return create_app(str(tmp_path / "app.sqlite3"), gateway=sales.DryRunGateway(), admin_handles=("boss",),
                      secret_key="test", mailer=MemoryMailer())


@pytest.fixture
def client(app):
    return app.test_client()


def csrf(c):
    with c.session_transaction() as s:
        s.setdefault("csrf", "test-token")
        return s["csrf"]


def post(c, url, data=None, **kw):
    d = dict(data or {})
    d.setdefault("csrf_token", csrf(c))
    return c.post(url, data=d, **kw)


def signup(c, handle, password=PASSWORD):
    return post(c, "/signup", {"handle": handle, "display_name": handle, "email": f"{handle}@example.com",
                               "password": password, "agree": "1"})


def test_full_flow(app):
    taro = app.test_client()
    assert signup(taro, "taro").status_code == 302
    assert post(taro, "/me/settings", {"display_name": "太郎", "amazon_tag": "taro-22"}).status_code == 302
    r = post(taro, "/me/items", {"url": "https://www.amazon.co.jp/dp/B0ABCDEFGH",
                                 "title": "コーヒー豆", "comment": "毎朝飲んでいます"})
    assert r.status_code == 303
    shop = app.test_client().get("/u/taro").get_data(as_text=True)   # 未ログインの訪問者から見る
    assert "【PR】" in shop and "コーヒー豆" in shop and 'rel="sponsored nofollow noopener"' in shop
    # リンクはASP発行URLを直接置く（リダイレクトしない）。クリック数は別送で記録
    assert 'href="https://www.amazon.co.jp/dp/B0ABCDEFGH?tag=taro-22"' in shop
    assert "Amazonのアソシエイトとして、太郎は" in shop
    assert taro.get("/go/1").status_code == 404
    assert app.test_client().post("/click/1").status_code == 204     # CSRF対象外（sendBeacon）
    assert ">1</td>" in taro.get("/me").get_data(as_text=True)

    # 自分の商品を出品し、別の利用者の紹介で、未ログインの購入者に売れる
    post(taro, "/me/products", {"title": "写真集PDF", "price_yen": "5000", "referral_percent": "10"})
    signup(app.test_client(), "hanako")
    buyer = app.test_client()
    page = buyer.get("/p/1?ref=hanako").get_data(as_text=True)
    assert "hanako さんの紹介" in page
    done = post(buyer, "/p/1/buy", {"ref": "hanako"}).get_data(as_text=True)
    assert "4052円" in done and "500円" in done
    dash = taro.get("/me").get_data(as_text=True)
    assert "4,052円" in dash


def test_self_referral_pays_no_referral(client):
    signup(client, "taro")
    post(client, "/me/products", {"title": "PDF", "price_yen": "1000", "referral_percent": "20"})
    done = post(client, "/p/1/buy", {"ref": "taro"}).get_data(as_text=True)
    assert "紹介料</td><td>0円" in done


def test_bad_settings_are_rejected(client):
    signup(client, "taro")
    r = post(client, "/me/settings", {"display_name": "太郎", "amazon_tag": "taro", "bank_code": "12"})
    body = r.get_data(as_text=True)
    assert r.status_code == 400 and "-22" in body and "銀行コードは半角数字4桁" in body


def test_html_is_escaped(client):
    signup(client, "taro")
    post(client, "/me/items", {"url": "https://example.com/x", "title": "<script>alert(1)</script>"})
    body = client.get("/u/taro").get_data(as_text=True)
    assert "<script>alert(1)</script>" not in body


# --- ログイン・権限 -------------------------------------------------------------

def test_signup_validation(client):
    r = post(client, "/signup", {"handle": "admin", "display_name": "x", "email": "bad", "password": "short"})
    body = r.get_data(as_text=True)
    assert r.status_code == 400
    assert "使えない語" in body and "メールアドレス" in body and "10字以上" in body and "同意" in body
    signup(client, "taro")
    r = signup(client, "taro")
    assert r.status_code == 400 and "使われています" in r.get_data(as_text=True)


def test_password_is_hashed_and_login_works(app, tmp_path):
    c = app.test_client()
    signup(c, "taro")
    row = connect(app.config["DB_PATH"]).execute("SELECT password_hash FROM users").fetchone()
    assert PASSWORD not in row["password_hash"]
    post(c, "/logout")
    assert c.get("/me").status_code == 302
    assert post(c, "/login", {"login": "taro", "password": "wrong-password"}).status_code == 400
    r = post(c, "/login", {"login": "taro@example.com", "password": PASSWORD, "next": "/me/settings"})
    assert r.status_code == 302 and r.headers["Location"].endswith("/me/settings")
    assert c.get("/me").status_code == 200


def test_login_does_not_redirect_offsite(client):
    signup(client, "taro")
    post(client, "/logout")
    r = post(client, "/login", {"login": "taro", "password": PASSWORD, "next": "//evil.example/"})
    assert r.headers["Location"].endswith("/me")


def test_login_lockout(client):
    signup(client, "taro")
    post(client, "/logout")
    for _ in range(10):
        post(client, "/login", {"login": "taro", "password": "nope-nope-nope"})
    assert post(client, "/login", {"login": "taro", "password": PASSWORD}).status_code == 429


def test_pages_require_login(client):
    for url in ("/me", "/me/settings", "/me/stripe", "/admin"):
        r = client.get(url)
        assert r.status_code == 302 and "/login" in r.headers["Location"]


def test_cannot_delete_other_users_items(app):
    taro, hanako = app.test_client(), app.test_client()
    signup(taro, "taro")
    post(taro, "/me/items", {"url": "https://example.com/x", "title": "taroの棚"})
    post(taro, "/me/products", {"title": "PDF", "price_yen": "1000", "referral_percent": "10"})
    signup(hanako, "hanako")
    assert post(hanako, "/me/items/1/delete").status_code == 404
    assert post(hanako, "/me/products/1/delete").status_code == 404
    assert "taroの棚" in taro.get("/u/taro").get_data(as_text=True)
    assert post(taro, "/me/products/1/delete").status_code == 303
    assert taro.get("/p/1").status_code == 404       # 販売停止した商品は買えない
    assert post(taro, "/me/items/1/delete").status_code == 303
    assert "taroの棚" not in taro.get("/u/taro").get_data(as_text=True)


def test_csrf_is_required(client):
    signup(client, "taro")
    r = client.post("/me/items", data={"url": "https://example.com/x", "title": "t"})
    assert r.status_code == 400 and "有効期限" in r.get_data(as_text=True)
    r = client.post("/me/items", data={"url": "https://example.com/x", "title": "t", "csrf_token": "wrong"})
    assert r.status_code == 400


def test_admin_only_for_admin_handles(app):
    c = app.test_client()
    signup(c, "taro")
    assert c.get("/admin").status_code == 403
    assert post(c, "/admin/sales/1/refund").status_code == 403
    boss = app.test_client()
    signup(boss, "boss")
    assert boss.get("/admin").status_code == 200


def test_security_headers_and_public_pages(client):
    for url in ("/", "/terms", "/privacy", "/tokushoho", "/disclosure", "/signup", "/login", "/healthz"):
        r = client.get(url)
        assert r.status_code == 200, url
        assert r.headers["X-Frame-Options"] == "DENY"
        assert "script-src 'self'" in r.headers["Content-Security-Policy"]
    assert "草案" in client.get("/terms").get_data(as_text=True)
    assert client.get("/u/nobody").status_code == 404


def test_admin_import_and_payout(app):
    taro, boss = app.test_client(), app.test_client()
    signup(taro, "taro")
    post(taro, "/me/settings", {"display_name": "taro", "bank_code": "0310", "branch_code": "101",
                                "account_type": "普通", "account_number": "1111111", "account_holder_kana": "ﾀﾛｳ"})
    signup(boss, "boss")
    r = post(boss, "/admin", {"action": "import", "csv":
        "asp,asp_order_id,handle,commission_yen,status,occurred_on\nvc,o1,taro,5000,received,2026-10-01"})
    assert "1件を取り込みました" in r.get_data(as_text=True)
    assert "4,000円" in taro.get("/me").get_data(as_text=True)     # 利用者のマイページに振込予定として出る
    out = post(boss, "/admin", {"action": "payout"}).get_data(as_text=True)
    assert "1件・合計 4000円" in out


# --- 返金時のStripe手数料の負担 ---------------------------------------------------

def test_account_debit_fee_matches_test_mode_measurements():
    # 2026-12-14 Stripeテストモードの実測値（連結アカウントからの引き落とし）
    assert [sales.account_debit_fee(a) for a in (100, 198, 201, 233)] == [2, 3, 3, 3]
    assert sales.debit_to_recover(198) == 201


def test_refund_fee_borne_by_platform_by_default():
    split = sales.compute_split(5000, 10, has_referrer=True)
    plan = sales.plan_refund(split)
    assert plan.bearer == "platform"
    assert (plan.refund_yen, plan.reverse_seller_yen, plan.reverse_referral_yen) == (5000, 4052, 500)
    assert (plan.seller_debit_yen, plan.platform_loss_yen, plan.seller_cost_yen) == (0, 198, 0)


def test_refund_fee_borne_by_seller():
    split = sales.compute_split(5000, 10, has_referrer=True)
    plan = sales.plan_refund(split, "seller")
    assert (plan.reverse_seller_yen, plan.reverse_referral_yen) == (4052, 500)
    # 198円を取り戻すには、引き落とし手数料3円を足した201円を売主から引き落とす
    assert (plan.seller_debit_yen, plan.platform_loss_yen, plan.seller_cost_yen) == (201, 0, 201)
    assert plan.seller_debit_yen - sales.account_debit_fee(plan.seller_debit_yen) == split.stripe_fee_yen


def test_refund_fee_bearer_setting(monkeypatch):
    monkeypatch.delenv("ANYLINK_REFUND_FEE_BEARER", raising=False)
    assert sales.refund_fee_bearer_from_env() == "platform"
    monkeypatch.setenv("ANYLINK_REFUND_FEE_BEARER", "seller")
    assert sales.refund_fee_bearer_from_env() == "seller"
    monkeypatch.setenv("ANYLINK_REFUND_FEE_BEARER", "buyer")
    with pytest.raises(sales.SaleError):
        sales.refund_fee_bearer_from_env()
    with pytest.raises(sales.SaleError):
        sales.plan_refund(sales.compute_split(5000, 10, True), "buyer")


@pytest.mark.parametrize("bearer,debit,loss", [("platform", "0円", "198円"), ("seller", "201円", "0円")])
def test_admin_refund_uses_configured_bearer(tmp_path, bearer, debit, loss):
    app = create_app(str(tmp_path / "a.sqlite3"), gateway=sales.DryRunGateway(), refund_fee_bearer=bearer,
                     admin_handles=("boss",), secret_key="test")
    taro, boss = app.test_client(), app.test_client()
    signup(taro, "taro")
    post(taro, "/me/products", {"title": "写真集PDF", "price_yen": "5000", "referral_percent": "10"})
    signup(app.test_client(), "hanako")
    post(app.test_client(), "/p/1/buy", {"ref": "hanako"})
    signup(boss, "boss")
    admin = boss.get("/admin").get_data(as_text=True)
    assert "全額返金" in admin
    done = post(boss, "/admin/sales/1/refund").get_data(as_text=True)
    assert f"売主からの追加引き落とし</td><td>{debit}" in done
    assert f"運営会社の赤字</td><td>{loss}" in done
    assert "4052円" in done and "500円" in done
    assert post(boss, "/admin/sales/1/refund").status_code == 400   # 二重返金しない


# --- Stripe の登録画面（本人確認・口座登録） -----------------------------------------

def test_stripe_onboarding_redirects_to_hosted_page_and_back(client):
    signup(client, "taro")
    assert "Stripe で本人確認・口座登録をする" in client.get("/me/settings").get_data(as_text=True)
    r = client.get("/me/stripe")
    assert r.status_code == 302 and "/me/stripe/return" in r.headers["Location"]
    back = client.get("/me/stripe/return").get_data(as_text=True)
    assert "Stripe の登録状況" in back


def test_old_database_is_migrated(tmp_path):
    import sqlite3
    path = str(tmp_path / "old.sqlite3")
    old = sqlite3.connect(path)
    old.execute("CREATE TABLE users (id INTEGER PRIMARY KEY, handle TEXT UNIQUE NOT NULL, display_name TEXT NOT NULL, "
                "email TEXT NOT NULL, amazon_tag TEXT, rakuten_id TEXT, vc_sid TEXT, vc_pid TEXT, bank_code TEXT, "
                "branch_code TEXT, account_type TEXT, account_number TEXT, account_holder_kana TEXT, stripe_account TEXT)")
    old.execute("CREATE TABLE products (id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL, title TEXT NOT NULL, "
                "price_yen INTEGER NOT NULL, referral_percent INTEGER NOT NULL)")
    old.commit()
    old.close()
    cols = {r[1] for r in connect(path).execute("PRAGMA table_info(users)")}
    assert "password_hash" in cols
    pcols = {r[1] for r in connect(path).execute("PRAGMA table_info(products)")}
    assert {"active", "description"} <= pcols


# --- パスワード変更・再設定・退会・クリック集計 ----------------------------------------

def test_password_change_logs_out_other_devices(app):
    pc, phone = app.test_client(), app.test_client()
    signup(pc, "taro")
    post(phone, "/login", {"login": "taro", "password": PASSWORD})
    assert phone.get("/me").status_code == 200
    assert post(pc, "/me/password", {"current": "wrong-wrong-1", "new": "another-pass-2"}).status_code == 400
    assert post(pc, "/me/password", {"current": PASSWORD, "new": "another-pass-2"}).status_code == 302
    assert pc.get("/me").status_code == 200          # 変えた端末はそのまま
    assert phone.get("/me").status_code == 302       # ほかの端末はログインし直し
    assert post(phone, "/login", {"login": "taro", "password": "another-pass-2"}).status_code == 302


def test_password_reset_by_email(app):
    c = app.test_client()
    signup(c, "taro")
    post(c, "/logout")
    sent = app.config["MAILER"].sent
    unknown = post(c, "/forgot", {"email": "nobody@example.com"}).get_data(as_text=True)
    assert sent == []                                  # 未登録には送らないが、
    known = post(c, "/forgot", {"email": "TARO@example.com"}).get_data(as_text=True)
    assert unknown == known                            # 画面は同じ（登録の有無を漏らさない）
    assert len(sent) == 1 and sent[0]["To"] == "taro@example.com"
    link = [l for l in sent[0].get_content().splitlines() if "/reset/" in l][0]
    path = link[link.index("/reset/"):]
    assert c.get(path).status_code == 200
    assert post(c, path, {"new": "short"}).status_code == 400
    assert post(c, path, {"new": "brand-new-pass-3"}).status_code == 302
    assert c.get("/me").status_code == 200
    assert c.get(path).status_code == 400              # 使い捨て
    post(c, "/logout")
    assert post(c, "/login", {"login": "taro", "password": "brand-new-pass-3"}).status_code == 302


def test_reset_token_expires(app, monkeypatch):
    c = app.test_client()
    signup(c, "taro")
    post(c, "/forgot", {"email": "taro@example.com"})
    body = app.config["MAILER"].sent[0].get_content()
    path = body[body.index("/reset/"):].split()[0]
    import anylink.app as appmod
    real = appmod.time.time
    monkeypatch.setattr(appmod.time, "time", lambda: real() + appmod.RESET_TOKEN_SECONDS + 1)
    assert c.get(path).status_code == 400


def test_delete_account(app):
    c = app.test_client()
    signup(c, "taro")
    post(c, "/me/items", {"url": "https://example.com/x", "title": "棚"})
    post(c, "/me/products", {"title": "PDF", "price_yen": "1000", "referral_percent": "10"})
    post(app.test_client(), "/p/1/buy", {})
    assert post(c, "/me/delete", {"password": "wrong-wrong-1"}).status_code == 400
    assert post(c, "/me/delete", {"password": PASSWORD}).status_code == 302
    assert c.get("/me").status_code == 302
    assert app.test_client().get("/u/taro").status_code == 404
    assert app.test_client().get("/p/1").status_code == 404
    conn = connect(app.config["DB_PATH"])
    u = conn.execute("SELECT * FROM users").fetchone()
    assert u["deleted"] == 1 and u["email"].endswith("@invalid") and u["password_hash"] is None
    assert conn.execute("SELECT COUNT(*) FROM sales").fetchone()[0] == 1     # 販売記録は残る
    assert post(c, "/login", {"login": "taro", "password": PASSWORD}).status_code == 400
    assert signup(app.test_client(), "taro").status_code == 302              # IDは再利用できる


def test_cannot_delete_with_unpaid_referral(app):
    c, boss = app.test_client(), app.test_client()
    signup(c, "taro")
    signup(boss, "boss")
    post(boss, "/admin", {"action": "import", "csv":
        "asp,asp_order_id,handle,commission_yen,status,occurred_on\nvc,o1,taro,1000,approved,2026-10-01"})
    assert "800円" in c.get("/me/delete").get_data(as_text=True)
    assert post(c, "/me/delete", {"password": PASSWORD}).status_code == 400


def test_clicks_are_deduplicated_and_owner_excluded(app):
    owner = app.test_client()
    signup(owner, "taro")
    post(owner, "/me/items", {"url": "https://example.com/x", "title": "棚"})
    visitor = app.test_client()
    for _ in range(5):
        visitor.post("/click/1", headers={"User-Agent": "A"})
    app.test_client().post("/click/1", headers={"User-Agent": "B"})
    owner.post("/click/1")
    assert visitor.post("/click/999").status_code == 204
    n = connect(app.config["DB_PATH"]).execute("SELECT clicks FROM items WHERE id=1").fetchone()[0]
    assert n == 2


def test_outbox_mailer_writes_file(tmp_path):
    OutboxMailer(str(tmp_path / "out")).send("a@example.com", "件名", "本文")
    files = list((tmp_path / "out").glob("*.eml"))
    assert len(files) == 1 and b"a@example.com" in files[0].read_bytes()


# --- 検索・AIに見つけてもらう仕組み ------------------------------------------------

def test_robots_and_sitemap(app):
    c = app.test_client()
    signup(c, "taro")
    post(c, "/me/items", {"url": "https://example.com/x", "title": "棚"})
    post(c, "/me/products", {"title": "PDF", "price_yen": "1000", "referral_percent": "10"})
    post(c, "/me/products", {"title": "止めた商品", "price_yen": "1000", "referral_percent": "10"})
    post(c, "/me/products/2/delete")
    signup(app.test_client(), "empty")                 # 何も並べていないショップは載せない
    robots = c.get("/robots.txt").get_data(as_text=True)
    assert "Disallow: /me" in robots and "Sitemap: http://localhost/sitemap.xml" in robots
    sm = c.get("/sitemap.xml")
    xml = sm.get_data(as_text=True)
    assert sm.mimetype == "application/xml"
    assert "<loc>http://localhost/u/taro</loc>" in xml and "<loc>http://localhost/p/1</loc>" in xml
    assert "/u/empty" not in xml and "/p/2" not in xml


def test_ogp_canonical_and_noindex(app):
    c = app.test_client()
    signup(c, "taro")
    post(c, "/me/products", {"title": "写真集PDF", "price_yen": "5000", "referral_percent": "10",
                             "description": "夜の東京"})
    page = app.test_client().get("/p/1?ref=hanako").get_data(as_text=True)
    assert '<link rel="canonical" href="http://localhost/p/1">' in page       # ?ref= は外す
    assert '<meta property="og:title" content="写真集PDF">' in page
    assert '<meta property="og:type" content="product">' in page
    assert "noindex" not in page
    assert 'name="robots" content="noindex"' in c.get("/me").get_data(as_text=True)
    assert 'name="robots" content="noindex"' in c.get("/me/settings").get_data(as_text=True)


def test_structured_data(app):
    import json, re
    c = app.test_client()
    signup(c, "taro")
    post(c, "/me/items", {"url": "https://www.amazon.co.jp/dp/B0ABCDEFGH", "title": "</script><b>豆"})
    post(c, "/me/products", {"title": "写真集PDF", "price_yen": "5000", "referral_percent": "10"})
    def ld(html):
        return json.loads(re.search(r'<script type="application/ld\+json">(.*?)</script>', html, re.S).group(1))
    product = ld(c.get("/p/1").get_data(as_text=True))
    assert product["@type"] == "Product" and product["offers"]["price"] == 5000
    assert product["offers"]["priceCurrency"] == "JPY"
    shop_html = c.get("/u/taro").get_data(as_text=True)
    shop = ld(shop_html)
    names = [e["name"] for e in shop["hasPart"]["itemListElement"]]
    assert names == ["</script><b>豆", "写真集PDF"]                 # 中身はJSONとして正しく読める
    assert "amazon.co.jp" not in json.dumps(shop)                    # アフィリエイトURLは載せない
    assert shop_html.count("</script>") == shop_html.count("<script")  # 商品名で script を閉じられない


# --- 商品棚・出品の編集と並べ替え ----------------------------------------------------

def test_edit_and_reorder_items(app):
    taro, hanako = app.test_client(), app.test_client()
    signup(taro, "taro")
    for t in ("一番目", "二番目", "三番目"):
        post(taro, "/me/items", {"url": "https://example.com/" + t, "title": t})
    def order():
        html = app.test_client().get("/u/taro").get_data(as_text=True)
        return [t for t in sorted(("一番目", "二番目", "三番目"), key=html.index)]
    assert order() == ["三番目", "二番目", "一番目"]                 # 新しい順
    assert post(taro, "/me/items/1/top").status_code == 303
    assert order() == ["一番目", "三番目", "二番目"]
    assert post(taro, "/me/items/2/edit", {"title": "", "comment": "x"}).status_code == 400
    assert post(taro, "/me/items/2/edit", {"title": "2番目（改）", "comment": "直しました"}).status_code == 303
    shop = app.test_client().get("/u/taro").get_data(as_text=True)
    assert "2番目（改）" in shop and "直しました" in shop
    signup(hanako, "hanako")
    assert hanako.get("/me/items/1/edit").status_code == 404        # 他人の棚は直せない
    assert post(hanako, "/me/items/1/top").status_code == 404


def test_edit_product_keeps_past_sales(app):
    taro = app.test_client()
    signup(taro, "taro")
    post(taro, "/me/products", {"title": "PDF", "price_yen": "5000", "referral_percent": "10"})
    post(app.test_client(), "/p/1/buy", {})
    assert post(taro, "/me/products/1/edit", {"title": "PDF", "price_yen": "50", "referral_percent": "10"}).status_code == 400
    assert post(taro, "/me/products/1/edit", {"title": "PDF 第2版", "description": "増補",
                                               "price_yen": "6000", "referral_percent": "20"}).status_code == 303
    page = app.test_client().get("/p/1").get_data(as_text=True)
    assert "PDF 第2版" in page and "6,000円" in page
    conn = connect(app.config["DB_PATH"])
    assert conn.execute("SELECT price_yen FROM sales").fetchone()[0] == 5000   # 過去の販売は変わらない
    post(taro, "/me/products/1/delete")
    assert taro.get("/me/products/1/edit").status_code == 404       # 販売停止したものは直せない
