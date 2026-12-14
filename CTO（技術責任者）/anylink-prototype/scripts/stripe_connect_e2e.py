"""Stripe Connect（テストモード）で、売主・紹介者のアカウント作成から代金の振り分けまでを通す。

前提: テスト用キーのアカウントで Connect が有効になっていること。
実行: STRIPE_SECRET_KEY=sk_test_... [STRIPE_CA_BUNDLE=...] .venv/bin/python scripts/stripe_connect_e2e.py

手順
 1. 日本の個人の連結アカウントを Accounts v2 で2つ作る（売主・紹介者）。本人情報は Stripe のテスト用の値
 2. 送金を受け取れる状態（stripe_transfers が active）になるまで待つ
 3. 5,000円・紹介料10%の商品をテストカードで決済（separate charges and transfers）
 4. 売主へ 4,052円、紹介者へ 500円を送金（source_transaction 付き）
 5. 運営会社の手元に残る額が「運営手数料 250円」になっているか、実際の手数料で確かめる
 6. 返金したときに、売主・紹介者への送金を取り消せるか確かめる（transfer reversal）
 7. 戻らない Stripe 手数料を「運営会社負担」「売主負担（account debit で引き落とし）」の両方で通す
 8. 本番用の作り方（本人情報は空）で連結アカウントを作り、Stripe の登録画面へのリンクを発行する
"""

from __future__ import annotations

import os
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import stripe  # noqa: E402

from anylink import sales  # noqa: E402

PRICE, REFERRAL_PERCENT = 5000, 10


def setup():
    key = os.environ.get("STRIPE_SECRET_KEY", "")
    if not key.startswith("sk_test_"):
        sys.exit("STRIPE_SECRET_KEY にテスト用キー（sk_test_）を入れてください")
    stripe.api_key = key
    if os.environ.get("STRIPE_CA_BUNDLE"):
        stripe.ca_bundle_path = os.environ["STRIPE_CA_BUNDLE"]


def create_individual(last_kana, first_kana, last_kanji, first_kanji, email) -> str:
    """日本の個人の連結アカウントを Accounts v2 で作る。

    2026年12月時点、このサンドボックスでは v1 の Account.create（type 指定・controller 指定とも）が
    「Accounts v2 を使うこと」と拒否されるため v2 を使う。損失の負担（losses_collector）は、
    受け取り専用（recipient）の構成では application しか選べない。
    """
    client = stripe.StripeClient(stripe.api_key)
    now = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    acct = client.v2.core.accounts.create({
        "contact_email": email,
        "display_name": f"{last_kanji}{first_kanji}（テスト）",
        "dashboard": "none",
        "defaults": {
            "currency": "jpy",
            "responsibilities": {"fees_collector": "application", "losses_collector": "application"},
            "profile": {"business_url": "https://accessible.stripe.com",
                        "product_description": "デジタル商品の販売（ANYLINK試作）"},
        },
        "identity": {
            "country": "JP", "entity_type": "individual",
            "individual": {
                "given_name": first_kanji, "surname": last_kanji,
                "date_of_birth": {"day": 1, "month": 1, "year": 1901},   # テストで本人確認が通る値
                "phone": "+81000000000", "email": email,
                "script_names": {
                    "kana": {"given_name": first_kana, "surname": last_kana},
                    "kanji": {"given_name": first_kanji, "surname": last_kanji},
                },
                "script_addresses": {
                    "kana": {"country": "JP", "postal_code": "1500001", "state": "ﾄｳｷﾖｳﾄ", "city": "ｼﾌﾞﾔ",
                             "town": "ｼﾞﾝｸﾞｳﾏｴ 1-", "line1": "27-15"},
                    "kanji": {"country": "JP", "postal_code": "1500001", "state": "東京都", "city": "渋谷区",
                              "town": "神宮前　１丁目", "line1": "２７－１５"},
                },
            },
            "attestations": {"terms_of_service": {"account": {"date": now, "ip": "8.8.8.8"}}},
        },
        "configuration": {
            "merchant": {"mcc": "5815"},
            "recipient": {"capabilities": {"stripe_balance": {"stripe_transfers": {"requested": True}}}},
        },
    })
    return acct.id


def transfers_status(acct_id: str):
    client = stripe.StripeClient(stripe.api_key)
    a = client.v2.core.accounts.retrieve(acct_id, {"include": ["configuration.recipient", "requirements"]})
    status = a.configuration.recipient.capabilities.stripe_balance.stripe_transfers.status
    due = [e.description for e in (a.requirements.entries or [])
           if any(i.capability == "stripe_balance.stripe_transfers" for i in e.impact.restricts_capabilities)]
    return status, due


def wait_transfers_active(acct_id: str, timeout=60) -> None:
    for _ in range(timeout // 3):
        status, due = transfers_status(acct_id)
        if status == "active":
            return
        time.sleep(3)
    raise SystemExit(f"{acct_id} の送金受け取り（stripe_transfers）が active になりません: {status} / 未提出: {due}")


def bt(obj_id_or_obj, kind):
    """運営会社の残高に効いた額（net）を返す。"""
    if kind == "charge":
        return stripe.Charge.retrieve(obj_id_or_obj, expand=["balance_transaction"]).balance_transaction
    if kind == "refund":
        return stripe.Refund.retrieve(obj_id_or_obj, expand=["balance_transaction"]).balance_transaction
    raise ValueError(kind)


def run_cycle(gw, seller, referrer, bearer) -> bool:
    """決済→振り分け→全額返金を1回通し、運営会社と売主の損益が設定どおりか確かめる。"""
    print(f"\n=== 返金手数料の負担: {'運営会社' if bearer == 'platform' else '売主'}（{bearer}） ===")
    split = sales.compute_split(PRICE, REFERRAL_PERCENT, has_referrer=True)
    sale = gw.charge_and_transfer(split, seller, referrer, f"ANYLINK Connect E2E ({bearer})")
    pi = stripe.PaymentIntent.retrieve(sale["payment_intent"])
    charge_bt = bt(pi.latest_charge, "charge")
    transferred = sum(t["amount"] for t in sale["transfers"])
    platform_after_sale = charge_bt.net - transferred
    print(f"  決済 {PRICE}円 → 手数料 {charge_bt.fee}円 / 売主 {split.seller_yen}円・紹介者 {split.referral_yen}円へ送金"
          f" / 運営会社の手元 {platform_after_sale}円（期待値 {split.platform_fee_yen}円）")
    ok = charge_bt.fee == split.stripe_fee_yen and platform_after_sale == split.platform_fee_yen

    plan = sales.plan_refund(split, bearer)
    res = gw.refund(sale, plan, seller)
    refund_bt = bt(res["refund"], "refund")
    reversed_total = sum(r["amount"] for r in res["reversals"])
    debit_net = bt(res["seller_debit"], "charge").net if res["seller_debit"] else 0
    platform_total = platform_after_sale + reversed_total + refund_bt.net + debit_net
    # 返金後の運営会社の損益は「運営手数料250円 − 返金による赤字」ではなく、手数料も返さないので −赤字 になる
    expected_platform = -plan.platform_loss_yen
    seller_total = split.seller_yen - next(r["amount"] for r in res["reversals"]
                                           if r["transfer"] == sale["transfers"][0]["id"]) - plan.seller_debit_yen
    print(f"  返金 {-refund_bt.net}円 / 送金の取り消し {reversed_total}円 / 売主からの引き落とし {plan.seller_debit_yen}円"
          f"（運営会社に入ったのは {debit_net}円）")
    print(f"  この1件の最終損益: 運営会社 {platform_total}円（期待値 {expected_platform}円）、"
          f"売主 {seller_total}円（期待値 {-plan.seller_cost_yen}円）、紹介者 0円")
    ok = ok and reversed_total == split.seller_yen + split.referral_yen
    ok = ok and platform_total == expected_platform and seller_total == -plan.seller_cost_yen
    print("  →", "OK" if ok else "NG")
    return ok


def main():
    setup()
    gw = sales.StripeTestGateway(stripe.api_key)
    print("1. アカウント作成（本人情報をAPIで入れる、テスト専用の作り方）")
    seller = create_individual("ﾔﾏﾀﾞ", "ﾀﾛｳ", "山田", "太郎", "seller-test@example.com")
    referrer = create_individual("ｻﾄｳ", "ﾊﾅｺ", "佐藤", "花子", "referrer-test@example.com")
    print("   売主", seller, "／ 紹介者", referrer)
    print("2. 送金を受け取れる状態か確認")
    wait_transfers_active(seller)
    wait_transfers_active(referrer)

    ok = run_cycle(gw, seller, referrer, "platform")
    ok = run_cycle(gw, seller, referrer, "seller") and ok

    print("\n3. Stripe の登録画面へのリンク（本番で使う作り方：本人情報は空で作り、本人が Stripe の画面で入力）")
    acct = gw.create_connected_account("onboarding-test@example.com")
    url = gw.onboarding_url(acct, "http://localhost:5000/u/test/stripe/return", "http://localhost:5000/u/test/stripe")
    status = gw.onboarding_status(acct)
    print(f"   {acct}: リンク {url.split('/setup/')[0]}/setup/…（有効期限 約5分・1回限り）")
    print(f"   登録前の状態: 受け取り {status['transfers']} / 出金 {status['payouts']} / 本人の入力待ち {len(status['currently_due'])}項目")
    link_ok = url.startswith("https://connect.stripe.com/") and status["transfers"] != "active"
    ok = ok and link_ok

    print("\n結果:", "OK" if ok else "NG（上の数字を確認）")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
