"""利用者自身の商品の販売と、紹介した別の利用者への紹介料。

Stripe Connect の separate charges and transfers を使う。
- 購入者の支払いは運営会社のStripeアカウントで受け、売主と紹介者のExpressアカウントへ送金する。
- 日本では運営会社と受取人が同じ国（JP）の場合だけ使える。海外の利用者には払えない。
- 紹介は1段まで（Stripeの禁止業種：手数料型のマルチ商法）。
- 売主が商品の売主で、運営会社は売主ではない。

StripeのAPIキーが無いとき、またはテスト用キー（sk_test_）でないときは、金額計算だけ行う
（DryRunGateway）。本番キーはこの試作では受け付けない。
"""

from __future__ import annotations

import os
import uuid
from dataclasses import dataclass

STRIPE_CARD_FEE_PERMILLE = 36      # 国内カード 3.6%（stripe.com/jp/pricing）。売主負担
PLATFORM_FEE_PERCENT = 5           # 運営会社の手数料（仮置き）
MAX_REFERRAL_PERCENT = 50
MIN_PRICE_YEN = 100


class SaleError(ValueError):
    pass


@dataclass(frozen=True)
class Split:
    price_yen: int
    stripe_fee_yen: int
    platform_fee_yen: int
    referral_yen: int
    seller_yen: int


def compute_split(price_yen: int, referral_percent: int, has_referrer: bool) -> Split:
    if price_yen < MIN_PRICE_YEN:
        raise SaleError(f"価格は{MIN_PRICE_YEN}円以上にしてください")
    if not 0 <= referral_percent <= MAX_REFERRAL_PERCENT:
        raise SaleError(f"紹介料率は0〜{MAX_REFERRAL_PERCENT}%です")
    stripe_fee = -(-price_yen * STRIPE_CARD_FEE_PERMILLE // 1000)   # 切り上げ（見積もり。実額はStripeの明細で確認）
    platform_fee = price_yen * PLATFORM_FEE_PERCENT // 100
    referral = price_yen * referral_percent // 100 if has_referrer else 0
    seller = price_yen - stripe_fee - platform_fee - referral
    if seller <= 0:
        raise SaleError("手数料と紹介料を引くと売主の取り分が残りません")
    return Split(price_yen, stripe_fee, platform_fee, referral, seller)


class DryRunGateway:
    """Stripeに接続せず、送金の予定だけを返す。"""

    live = False

    def create_connected_account(self, email: str) -> str:
        return f"acct_dryrun_{uuid.uuid4().hex[:12]}"

    def onboarding_url(self, account_id: str, return_url: str) -> str:
        return return_url + "?dryrun=1"

    def charge_and_transfer(self, split: Split, seller_account: str, referrer_account: str | None,
                            description: str) -> dict:
        group = f"dryrun_{uuid.uuid4().hex[:12]}"
        transfers = [{"destination": seller_account, "amount": split.seller_yen}]
        if referrer_account and split.referral_yen:
            transfers.append({"destination": referrer_account, "amount": split.referral_yen})
        return {"transfer_group": group, "transfers": transfers, "live": False}


class StripeTestGateway:
    """Stripeのテストモードで実際にAPIを呼ぶ。api.stripe.com への接続許可とテストキーが要る。"""

    live = True

    def __init__(self, secret_key: str):
        import stripe
        if not secret_key.startswith("sk_test_"):
            raise SaleError("試作ではテスト用キー（sk_test_）しか使えません")
        stripe.api_key = secret_key
        self.stripe = stripe

    def create_connected_account(self, email: str) -> str:
        acct = self.stripe.Account.create(
            type="express", country="JP", email=email,
            capabilities={"card_payments": {"requested": True}, "transfers": {"requested": True}},
        )
        return acct.id

    def onboarding_url(self, account_id: str, return_url: str) -> str:
        link = self.stripe.AccountLink.create(account=account_id, refresh_url=return_url,
                                              return_url=return_url, type="account_onboarding")
        return link.url

    def charge_and_transfer(self, split: Split, seller_account: str, referrer_account: str | None,
                            description: str) -> dict:
        group = f"anylink_{uuid.uuid4().hex[:12]}"
        # テスト用カード（pm_card_jp ではなく汎用の pm_card_visa）で即時に確定させる
        intent = self.stripe.PaymentIntent.create(
            amount=split.price_yen, currency="jpy", payment_method="pm_card_visa",
            payment_method_types=["card"], confirm=True, transfer_group=group, description=description,
        )
        charge_id = intent.latest_charge
        transfers = []
        for dest, amount in ((seller_account, split.seller_yen),
                             (referrer_account, split.referral_yen)):
            if dest and amount:
                t = self.stripe.Transfer.create(amount=amount, currency="jpy", destination=dest,
                                                source_transaction=charge_id, transfer_group=group)
                transfers.append({"destination": dest, "amount": amount, "id": t.id})
        return {"transfer_group": group, "payment_intent": intent.id, "transfers": transfers, "live": True}


def gateway_from_env():
    key = os.environ.get("STRIPE_SECRET_KEY", "")
    if key.startswith("sk_test_"):
        return StripeTestGateway(key)
    return DryRunGateway()
