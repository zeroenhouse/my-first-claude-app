"""利用者自身の商品の販売と、紹介した別の利用者への紹介料。

Stripe Connect の separate charges and transfers を使う。
- 購入者の支払いは運営会社のStripeアカウントで受け、売主と紹介者の連結アカウント（Accounts v2）へ送金する。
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
FEE_TAX_PERCENT = 10               # 手数料にかかる消費税。テストモードの実測で確認（5,000円→180円＋税18円）
PLATFORM_FEE_PERCENT = 5           # 運営会社の手数料（仮置き）
MAX_REFERRAL_PERCENT = 50
MIN_PRICE_YEN = 100

# 返金したとき、元の決済の Stripe 手数料は戻らない（2026-12-14 テストモードで確認）。
# その分を誰が負担するか。platform: 運営会社がかぶる（初期値）。seller: 売主の連結アカウントから引き落とす
REFUND_FEE_BEARERS = ("platform", "seller")
DEFAULT_REFUND_FEE_BEARER = "platform"
# 連結アカウントからの引き落とし（account debit）にも手数料がかかる。テストモードの実測で
# 100円→2円、198円→3円、201円→3円、233円→3円。1.5%の四捨五入と一致
ACCOUNT_DEBIT_FEE_PERMILLE = 15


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
    # 手数料3.6%（切り上げ）＋その消費税10%（切り捨て）。2026-12-13 テストモードで
    # 5,000円→198円、1,500円→59円を実測し、この式と一致することを確認した
    base_fee = -(-price_yen * STRIPE_CARD_FEE_PERMILLE // 1000)
    stripe_fee = base_fee + base_fee * FEE_TAX_PERCENT // 100
    platform_fee = price_yen * PLATFORM_FEE_PERCENT // 100
    referral = price_yen * referral_percent // 100 if has_referrer else 0
    seller = price_yen - stripe_fee - platform_fee - referral
    if seller <= 0:
        raise SaleError("手数料と紹介料を引くと売主の取り分が残りません")
    return Split(price_yen, stripe_fee, platform_fee, referral, seller)


def refund_fee_bearer_from_env() -> str:
    value = os.environ.get("ANYLINK_REFUND_FEE_BEARER", DEFAULT_REFUND_FEE_BEARER).strip().lower()
    if value not in REFUND_FEE_BEARERS:
        raise SaleError(f"ANYLINK_REFUND_FEE_BEARER は {' / '.join(REFUND_FEE_BEARERS)} のどれかにしてください: {value}")
    return value


def account_debit_fee(amount_yen: int) -> int:
    """連結アカウントからの引き落とし手数料（1.5%、四捨五入）。"""
    return (amount_yen * ACCOUNT_DEBIT_FEE_PERMILLE + 500) // 1000


def debit_to_recover(net_yen: int) -> int:
    """引き落とし手数料を引いた後に運営会社の手元へ net_yen 残る、最小の引き落とし額。"""
    gross = net_yen
    while gross - account_debit_fee(gross) < net_yen:
        gross += 1
    return gross


@dataclass(frozen=True)
class RefundPlan:
    bearer: str
    refund_yen: int              # 購入者へ返す額（全額）
    reverse_seller_yen: int      # 売主への送金の取り消し
    reverse_referral_yen: int    # 紹介者への送金の取り消し
    seller_debit_yen: int        # 売主の連結アカウントから追加で引き落とす額
    platform_loss_yen: int       # 返金で運営会社に残る赤字
    seller_cost_yen: int         # 返金で売主が失う額（受け取った代金の取り消し分は含めない）


def plan_refund(split: Split, bearer: str = DEFAULT_REFUND_FEE_BEARER) -> RefundPlan:
    """全額返金のときの資金の戻し方。送金は全額取り消し、戻らない Stripe 手数料の負担者だけを切り替える。"""
    if bearer not in REFUND_FEE_BEARERS:
        raise SaleError(f"手数料の負担者は {' / '.join(REFUND_FEE_BEARERS)} のどれかです: {bearer}")
    if bearer == "seller":
        debit = debit_to_recover(split.stripe_fee_yen)
        return RefundPlan(bearer, split.price_yen, split.seller_yen, split.referral_yen,
                          seller_debit_yen=debit, platform_loss_yen=0, seller_cost_yen=debit)
    return RefundPlan(bearer, split.price_yen, split.seller_yen, split.referral_yen,
                      seller_debit_yen=0, platform_loss_yen=split.stripe_fee_yen, seller_cost_yen=0)


class DryRunGateway:
    """Stripeに接続せず、送金の予定だけを返す。"""

    live = False

    def create_connected_account(self, email: str) -> str:
        return f"acct_dryrun_{uuid.uuid4().hex[:12]}"

    def onboarding_url(self, account_id: str, return_url: str, refresh_url: str | None = None) -> str:
        return return_url + "?dryrun=1"

    def onboarding_status(self, account_id: str) -> dict:
        return {"transfers": "dryrun", "payouts": "dryrun", "currently_due": []}

    def charge_and_transfer(self, split: Split, seller_account: str, referrer_account: str | None,
                            description: str) -> dict:
        group = f"dryrun_{uuid.uuid4().hex[:12]}"
        transfers = [{"destination": seller_account, "amount": split.seller_yen}]
        if referrer_account and split.referral_yen:
            transfers.append({"destination": referrer_account, "amount": split.referral_yen})
        return {"transfer_group": group, "transfers": transfers, "live": False}

    def refund(self, sale: dict, plan: RefundPlan, seller_account: str) -> dict:
        return {"refund": None, "reversals": [{"transfer": t.get("id"), "amount": t["amount"]}
                                             for t in sale.get("transfers", [])],
                "seller_debit": plan.seller_debit_yen or None, "live": False}


class StripeTestGateway:
    """Stripeのテストモードで実際にAPIを呼ぶ。api.stripe.com への接続許可とテストキーが要る。"""

    live = True

    def __init__(self, secret_key: str):
        import stripe
        if not secret_key.startswith("sk_test_"):
            raise SaleError("試作ではテスト用キー（sk_test_）しか使えません")
        stripe.api_key = secret_key
        if os.environ.get("STRIPE_CA_BUNDLE"):          # 社内プロキシ経由で使う場合の証明書
            stripe.ca_bundle_path = os.environ["STRIPE_CA_BUNDLE"]
        self.stripe = stripe

    def create_connected_account(self, email: str) -> str:
        """売主・紹介者の連結アカウントを作る（本人情報は空のまま）。

        本人確認と口座登録は onboarding_url の Stripe の登録画面で本人が入力する。
        v1 の Account.create は新規連携では拒否されるため Accounts v2 を使う（2026-12-14 確認）。
        受け取り専用（recipient）構成では損失の負担者は運営会社（application）しか選べない。
        """
        client = self.stripe.StripeClient(self.stripe.api_key)
        acct = client.v2.core.accounts.create({
            "contact_email": email,
            "dashboard": "express",          # 売主が入金状況を見られる簡易ダッシュボード
            "identity": {"country": "JP"},
            "defaults": {"currency": "jpy",
                         "responsibilities": {"fees_collector": "application", "losses_collector": "application"}},
            "configuration": {"recipient": {"capabilities": {
                "stripe_balance": {"stripe_transfers": {"requested": True}}}}},
        })
        return acct.id

    def onboarding_url(self, account_id: str, return_url: str, refresh_url: str | None = None) -> str:
        """Stripe の登録画面（本人確認・口座登録）へのリンク。有効期限は約5分で、1回しか使えない。
        期限切れで開くと refresh_url に戻るので、そこで作り直す。"""
        link = self.stripe.AccountLink.create(account=account_id, refresh_url=refresh_url or return_url,
                                              return_url=return_url, type="account_onboarding")
        return link.url

    def onboarding_status(self, account_id: str) -> dict:
        """送金・出金ができる状態か、本人がまだ入力すべき項目は何か。"""
        client = self.stripe.StripeClient(self.stripe.api_key)
        a = client.v2.core.accounts.retrieve(account_id, {"include": ["configuration.recipient", "requirements"]})
        bal = a.configuration.recipient.capabilities.stripe_balance
        due = sorted({e.description for e in (a.requirements.entries or [])})
        return {"transfers": bal.stripe_transfers.status, "payouts": bal.payouts.status if bal.payouts else None,
                "currently_due": due}

    def charge_and_transfer(self, split: Split, seller_account: str, referrer_account: str | None,
                            description: str) -> dict:
        group = f"anylink_{uuid.uuid4().hex[:12]}"
        # テスト用カードで即時に確定させる
        intent = self.stripe.PaymentIntent.create(
            amount=split.price_yen, currency="jpy", payment_method="pm_card_visa", confirm=True,
            automatic_payment_methods={"enabled": True, "allow_redirects": "never"},
            transfer_group=group, description=description,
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


    def refund(self, sale: dict, plan: RefundPlan, seller_account: str) -> dict:
        """全額返金し、売主・紹介者への送金を取り消す。売主負担なら手数料分を売主から引き落とす。"""
        refund = self.stripe.Refund.create(payment_intent=sale["payment_intent"])
        reversals = []
        for t in sale["transfers"]:
            r = self.stripe.Transfer.create_reversal(t["id"], amount=t["amount"])
            reversals.append({"transfer": t["id"], "amount": r.amount, "id": r.id})
        debit_id = None
        if plan.seller_debit_yen:
            # account debit。売主の残高が足りなければマイナス残高になり、次の入金や口座から回収される
            debit = self.stripe.Charge.create(amount=plan.seller_debit_yen, currency="jpy", source=seller_account,
                                              description="返金時のStripe手数料（売主負担）")
            debit_id = debit.id
        return {"refund": refund.id, "reversals": reversals, "seller_debit": debit_id, "live": True}


def gateway_from_env():
    key = os.environ.get("STRIPE_SECRET_KEY", "")
    if key.startswith("sk_test_"):
        return StripeTestGateway(key)
    return DryRunGateway()
