"""Stripe Connect（テストモード）で、売主・紹介者のアカウント作成から代金の振り分けまでを通す。

前提: テスト用キーのアカウントで Connect が有効になっていること。
実行: STRIPE_SECRET_KEY=sk_test_... [STRIPE_CA_BUNDLE=...] .venv/bin/python scripts/stripe_connect_e2e.py

手順
 1. 日本の個人の Custom アカウントを2つ作る（売主・紹介者）。本人情報・口座は Stripe のテスト用の値
 2. 送金を受け取れる状態（transfers が active）になるまで待つ
 3. 5,000円・紹介料10%の商品をテストカードで決済（separate charges and transfers）
 4. 売主へ 4,052円、紹介者へ 500円を送金（source_transaction 付き）
 5. 運営会社の手元に残る額が「運営手数料 250円」になっているか、実際の手数料で確かめる
 6. 返金したときに、売主・紹介者への送金を取り消せるか確かめる（transfer reversal）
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
    acct = stripe.Account.create(
        type="custom", country="JP", email=email, business_type="individual",
        capabilities={"card_payments": {"requested": True}, "transfers": {"requested": True}},
        business_profile={"mcc": "5815", "url": "https://accessible.stripe.com",
                          "product_description": "デジタル商品の販売（ANYLINK試作）"},
        individual={
            "first_name_kana": first_kana, "last_name_kana": last_kana,
            "first_name_kanji": first_kanji, "last_name_kanji": last_kanji,
            "dob": {"day": 1, "month": 1, "year": 1901},          # テストで本人確認が通る値
            "gender": "female", "email": email, "phone": "+81000000000",
            "address_kana": {"postal_code": "1500001", "state": "ﾄｳｷﾖｳﾄ", "city": "ｼﾌﾞﾔ",
                             "town": "ｼﾞﾝｸﾞｳﾏｴ 1-", "line1": "27-15"},
            "address_kanji": {"postal_code": "1500001", "state": "東京都", "city": "渋谷区",
                              "town": "神宮前　１丁目", "line1": "２７－１５"},
            "verification": {"document": {"front": "file_identity_document_success"}},
        },
        external_account={"object": "bank_account", "country": "JP", "currency": "jpy",
                          "routing_number": "1100000", "account_number": "0001234",
                          "account_holder_name": f"{last_kana} {first_kana}"},
        tos_acceptance={"date": int(time.time()), "ip": "8.8.8.8"},
    )
    return acct.id


def wait_transfers_active(acct_id: str, timeout=60) -> None:
    for _ in range(timeout // 3):
        a = stripe.Account.retrieve(acct_id)
        if a.capabilities.get("transfers") == "active":
            return
        time.sleep(3)
    a = stripe.Account.retrieve(acct_id)
    raise SystemExit(f"{acct_id} の transfers が active になりません: {a.capabilities} / 未提出: {a.requirements.currently_due}")


def main():
    setup()
    print("1. アカウント作成")
    seller = create_individual("ﾔﾏﾀﾞ", "ﾀﾛｳ", "山田", "太郎", "seller-test@example.com")
    referrer = create_individual("ｻﾄｳ", "ﾊﾅｺ", "佐藤", "花子", "referrer-test@example.com")
    print("   売主", seller, "／ 紹介者", referrer)
    print("2. 送金を受け取れる状態か確認")
    wait_transfers_active(seller)
    wait_transfers_active(referrer)

    print("3-4. 決済と振り分け")
    split = sales.compute_split(PRICE, REFERRAL_PERCENT, has_referrer=True)
    gw = sales.StripeTestGateway(stripe.api_key)
    result = gw.charge_and_transfer(split, seller, referrer, "ANYLINK Connect E2E")
    print("  ", result)

    print("5. 運営会社の手元に残る額")
    pi = stripe.PaymentIntent.retrieve(result["payment_intent"])
    ch = stripe.Charge.retrieve(pi.latest_charge, expand=["balance_transaction"])
    fee = ch.balance_transaction.fee
    transferred = sum(t["amount"] for t in result["transfers"])
    platform_net = PRICE - fee - transferred
    print(f"   決済 {PRICE}円 − 手数料 {fee}円（見積もり {split.stripe_fee_yen}円）− 送金 {transferred}円 = {platform_net}円"
          f"（期待値 {split.platform_fee_yen}円）")
    ok = fee == split.stripe_fee_yen and platform_net == split.platform_fee_yen

    print("6. 返金と送金の取り消し")
    stripe.Refund.create(payment_intent=pi.id)
    for t in result["transfers"]:
        stripe.Transfer.create_reversal(t["id"])
        tr = stripe.Transfer.retrieve(t["id"])
        print(f"   {t['destination']}: 送金 {tr.amount}円 → 取り消し {tr.amount_reversed}円")
        ok = ok and tr.amount_reversed == tr.amount

    print("結果:", "OK" if ok else "NG（上の数字を確認）")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
