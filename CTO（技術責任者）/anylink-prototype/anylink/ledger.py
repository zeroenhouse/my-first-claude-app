"""報酬台帳：ASPから運営会社が受け取る報酬の、利用者別の記録と80%分配の計算。

対象は、運営会社が承諾を得たうえで一括受領する案件だけ
（バリューコマース第11条・第14条、A8.net 8.1.4・8.1.8・9.2 の承諾が前提）。
BYO-ID方式のリンク（Amazon・楽天など）の報酬は利用者に直接入るので、ここには載せない。

状態の流れ: pending（発生）→ approved（確定）→ received（運営会社に入金）→ paid（利用者に振込）
          pending/approved → reversed（否認・キャンセル）
利用者への支払いは received になった分だけ。先払いはしない。
金額はすべて円の整数。利用者分は切り捨て、端数は運営会社分にする。
"""

from __future__ import annotations

import csv
import io
import sqlite3
from dataclasses import dataclass
from datetime import date

USER_SHARE_PERCENT = 80
MIN_PAYOUT_YEN = 3000          # 少額の振込は手数料負けするため、この額に満たない分は翌月へ繰り越す
TRANSFER_FEE_YEN = 100         # GMOあおぞらネット銀行 他行宛て（2026-08-17以降）。運営会社負担

VALID_TRANSITIONS = {
    "pending": {"approved", "reversed"},
    "approved": {"received", "reversed"},
    "received": {"paid"},
    "paid": set(),
    "reversed": set(),
}


class LedgerError(ValueError):
    pass


def split(commission_yen: int) -> tuple[int, int]:
    """(利用者分, 運営会社分) を返す。"""
    if commission_yen < 0:
        raise LedgerError("報酬額が負です")
    user = commission_yen * USER_SHARE_PERCENT // 100
    return user, commission_yen - user


def record_conversion(db: sqlite3.Connection, user_id: int, asp: str, asp_order_id: str,
                      commission_yen: int, occurred_on: date) -> int:
    user_share, operator_share = split(commission_yen)
    cur = db.execute(
        """INSERT INTO conversions (user_id, asp, asp_order_id, commission_yen, user_share_yen,
                                    operator_share_yen, status, occurred_on)
           VALUES (?, ?, ?, ?, ?, ?, 'pending', ?)""",
        (user_id, asp, asp_order_id, commission_yen, user_share, operator_share, occurred_on.isoformat()))
    db.commit()
    return cur.lastrowid


def set_status(db: sqlite3.Connection, asp: str, asp_order_id: str, new_status: str) -> None:
    row = db.execute("SELECT id, status FROM conversions WHERE asp=? AND asp_order_id=?",
                     (asp, asp_order_id)).fetchone()
    if row is None:
        raise LedgerError(f"成果が見つかりません: {asp} {asp_order_id}")
    if new_status not in VALID_TRANSITIONS[row["status"]]:
        raise LedgerError(f"{row['status']} から {new_status} には変えられません")
    db.execute("UPDATE conversions SET status=? WHERE id=?", (new_status, row["id"]))
    db.commit()


def balances(db: sqlite3.Connection, user_id: int) -> dict[str, int]:
    rows = db.execute("""SELECT status, SUM(user_share_yen) AS total FROM conversions
                         WHERE user_id=? GROUP BY status""", (user_id,)).fetchall()
    result = {s: 0 for s in VALID_TRANSITIONS}
    for r in rows:
        result[r["status"]] = r["total"] or 0
    return result


@dataclass(frozen=True)
class PayoutLine:
    user_id: int
    bank_code: str
    branch_code: str
    account_type: str
    account_number: str
    account_holder_kana: str
    amount_yen: int


def build_payout_batch(db: sqlite3.Connection, pay_on: date) -> tuple[list[PayoutLine], int]:
    """入金済み（received）の利用者分を集計し、最低支払額以上の人だけ振込対象にする。

    戻り値: (振込明細, 運営会社が負担する振込手数料の合計)
    振込対象になった成果は paid にし、payouts に記録する。
    """
    rows = db.execute(
        """SELECT u.id, u.bank_code, u.branch_code, u.account_type, u.account_number,
                  u.account_holder_kana, SUM(c.user_share_yen) AS total
           FROM conversions c JOIN users u ON u.id = c.user_id
           WHERE c.status='received' GROUP BY u.id""").fetchall()
    lines = []
    for r in rows:
        if r["total"] < MIN_PAYOUT_YEN:
            continue
        if not (r["bank_code"] and r["account_number"] and r["account_holder_kana"]):
            continue  # 口座未登録の人は繰り越す
        lines.append(PayoutLine(r["id"], r["bank_code"], r["branch_code"], r["account_type"],
                                r["account_number"], r["account_holder_kana"], r["total"]))
    for line in lines:
        cur = db.execute("INSERT INTO payouts (user_id, amount_yen, fee_yen, paid_on) VALUES (?, ?, ?, ?)",
                         (line.user_id, line.amount_yen, TRANSFER_FEE_YEN, pay_on.isoformat()))
        db.execute("""UPDATE conversions SET status='paid', payout_id=?
                      WHERE user_id=? AND status='received'""", (cur.lastrowid, line.user_id))
    db.commit()
    return lines, TRANSFER_FEE_YEN * len(lines)


def payout_csv(lines: list[PayoutLine]) -> str:
    """銀行の総合振込に取り込む前の確認用CSV。

    実際のアップロード形式（全銀協フォーマットなど）は、GMOあおぞらネット銀行の
    法人口座開設後に仕様書を見て合わせる。ここでは列の中身を確かめるためのもの。
    """
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["銀行コード", "支店コード", "預金種目", "口座番号", "受取人名（カナ）", "金額"])
    for line in lines:
        w.writerow([line.bank_code, line.branch_code, line.account_type, line.account_number,
                    line.account_holder_kana, line.amount_yen])
    return buf.getvalue()
