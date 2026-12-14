from datetime import date
from urllib.parse import parse_qs, unquote, urlparse

import pytest

from anylink import ledger, sales
from anylink.app import create_app, import_conversions
from anylink.db import connect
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

@pytest.fixture
def client(tmp_path):
    app = create_app(str(tmp_path / "app.sqlite3"), gateway=sales.DryRunGateway())
    return app.test_client()


def signup(client, handle):
    return client.post("/signup", data={"handle": handle, "display_name": handle, "email": f"{handle}@example.com"})


def test_full_flow(client):
    assert signup(client, "taro").status_code == 302
    client.post("/u/taro/settings", data={"amazon_tag": "taro-22"})
    r = client.post("/u/taro/items", data={"url": "https://www.amazon.co.jp/dp/B0ABCDEFGH",
                                           "title": "コーヒー豆", "comment": "毎朝飲んでいます"})
    assert r.status_code == 302
    shop = client.get("/u/taro").get_data(as_text=True)
    assert "【PR】" in shop and "コーヒー豆" in shop and 'rel="sponsored nofollow"' in shop
    # リンクはASP発行URLを直接置く（リダイレクトしない）。クリック数は別送で記録
    assert 'href="https://www.amazon.co.jp/dp/B0ABCDEFGH?tag=taro-22"' in shop
    assert "Amazonのアソシエイトとして" in shop
    assert client.get("/go/1").status_code == 404
    assert client.post("/click/1").status_code == 204
    assert "クリック 1" in client.get("/u/taro").get_data(as_text=True)

    # 自分の商品を登録し、別の利用者の紹介で売れる
    client.post("/u/taro/products", data={"title": "写真集PDF", "price_yen": "5000", "referral_percent": "10"})
    signup(client, "hanako")
    page = client.get("/p/1?ref=hanako").get_data(as_text=True)
    assert "hanako さんの紹介" in page
    done = client.post("/p/1/buy", data={"ref": "hanako"}).get_data(as_text=True)
    assert "4052円" in done and "500円" in done


def test_self_referral_pays_no_referral(client):
    signup(client, "taro")
    client.post("/u/taro/products", data={"title": "PDF", "price_yen": "1000", "referral_percent": "20"})
    done = client.post("/p/1/buy", data={"ref": "taro"}).get_data(as_text=True)
    assert "紹介料</td><td>0円" in done


def test_bad_settings_are_rejected(client):
    signup(client, "taro")
    r = client.post("/u/taro/settings", data={"amazon_tag": "taro"})
    assert "-22" in r.get_data(as_text=True)


def test_html_is_escaped(client):
    signup(client, "taro")
    client.post("/u/taro/items", data={"url": "https://example.com/x", "title": "<script>alert(1)</script>"})
    body = client.get("/u/taro").get_data(as_text=True)
    assert "<script>alert(1)</script>" not in body


def test_admin_import_and_payout(client):
    signup(client, "taro")
    client.post("/u/taro/settings", data={"bank_code": "0310", "branch_code": "101", "account_type": "普通",
                                          "account_number": "1111111", "account_holder_kana": "ﾀﾛｳ"})
    r = client.post("/admin", data={"action": "import", "csv":
        "asp,asp_order_id,handle,commission_yen,status,occurred_on\nvc,o1,taro,5000,received,2026-10-01"})
    assert "1件を取り込みました" in r.get_data(as_text=True)
    out = client.post("/admin", data={"action": "payout"}).get_data(as_text=True)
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
    app = create_app(str(tmp_path / "a.sqlite3"), gateway=sales.DryRunGateway(), refund_fee_bearer=bearer)
    c = app.test_client()
    signup(c, "taro")
    c.post("/u/taro/products", data={"title": "写真集PDF", "price_yen": "5000", "referral_percent": "10"})
    signup(c, "hanako")
    c.post("/p/1/buy", data={"ref": "hanako"})
    admin = c.get("/admin").get_data(as_text=True)
    assert "全額返金" in admin
    done = c.post("/admin/sales/1/refund").get_data(as_text=True)
    assert f"売主からの追加引き落とし</td><td>{debit}" in done
    assert f"運営会社の赤字</td><td>{loss}" in done
    assert "4052円" in done and "500円" in done
    assert c.post("/admin/sales/1/refund").status_code == 400   # 二重返金しない


# --- Stripe の登録画面（本人確認・口座登録） -----------------------------------------

def test_stripe_onboarding_redirects_to_hosted_page_and_back(client):
    signup(client, "taro")
    assert "Stripe で本人確認・口座登録をする" in client.get("/u/taro/settings").get_data(as_text=True)
    r = client.get("/u/taro/stripe")
    assert r.status_code == 302 and "/u/taro/stripe/return" in r.headers["Location"]
    back = client.get("/u/taro/stripe/return").get_data(as_text=True)
    assert "Stripe の登録状況" in back
