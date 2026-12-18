from __future__ import annotations

import sqlite3

SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY,
    handle TEXT UNIQUE NOT NULL,
    display_name TEXT NOT NULL,
    email TEXT NOT NULL,
    amazon_tag TEXT, rakuten_id TEXT, vc_sid TEXT, vc_pid TEXT,
    bank_code TEXT, branch_code TEXT, account_type TEXT, account_number TEXT, account_holder_kana TEXT,
    stripe_account TEXT,
    password_hash TEXT,
    deleted INTEGER NOT NULL DEFAULT 0,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS items (           -- 第三者の商品（商品棚）
    id INTEGER PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id),
    store TEXT NOT NULL,
    original_url TEXT NOT NULL,
    link_url TEXT NOT NULL,
    monetized INTEGER NOT NULL,
    title TEXT NOT NULL,
    comment TEXT,
    clicks INTEGER NOT NULL DEFAULT 0,
    sort_order INTEGER NOT NULL DEFAULT 0     -- 大きいほど上に出す（「先頭へ」で最大＋1）
);
CREATE TABLE IF NOT EXISTS products (        -- 利用者自身の商品
    id INTEGER PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id),
    title TEXT NOT NULL,
    price_yen INTEGER NOT NULL,
    referral_percent INTEGER NOT NULL,
    description TEXT,
    active INTEGER NOT NULL DEFAULT 1          -- 販売停止は論理削除（販売記録が参照するため）
);
CREATE TABLE IF NOT EXISTS sales (
    id INTEGER PRIMARY KEY,
    product_id INTEGER NOT NULL REFERENCES products(id),
    referrer_id INTEGER REFERENCES users(id),
    price_yen INTEGER NOT NULL, stripe_fee_yen INTEGER NOT NULL, platform_fee_yen INTEGER NOT NULL,
    referral_yen INTEGER NOT NULL, seller_yen INTEGER NOT NULL,
    transfer_group TEXT NOT NULL, live INTEGER NOT NULL,
    payment_intent TEXT, transfers_json TEXT,                -- 返金時に送金を取り消すための記録
    refunded INTEGER NOT NULL DEFAULT 0, refund_fee_bearer TEXT,
    seller_debit_yen INTEGER, platform_loss_yen INTEGER,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS conversions (     -- 運営会社が一括受領する案件の成果
    id INTEGER PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id),
    asp TEXT NOT NULL,
    asp_order_id TEXT NOT NULL,
    commission_yen INTEGER NOT NULL,
    user_share_yen INTEGER NOT NULL,
    operator_share_yen INTEGER NOT NULL,
    status TEXT NOT NULL,
    occurred_on TEXT NOT NULL,
    payout_id INTEGER REFERENCES payouts(id),
    UNIQUE (asp, asp_order_id)
);
CREATE TABLE IF NOT EXISTS payouts (
    id INTEGER PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id),
    amount_yen INTEGER NOT NULL,
    fee_yen INTEGER NOT NULL,
    paid_on TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS password_resets (  -- 再設定用の使い捨てトークン（ハッシュだけ保存）
    token_hash TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id),
    expires_at REAL NOT NULL,
    used INTEGER NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS click_log (        -- 同じ訪問者の連打を1回に数えるための記録
    item_id INTEGER NOT NULL,
    visitor TEXT NOT NULL,                     -- IPとブラウザ情報のハッシュ（生のIPは保存しない）
    bucket INTEGER NOT NULL,                   -- 1時間単位の時刻
    PRIMARY KEY (item_id, visitor, bucket)
);
"""


# 既存のDBに後から足した列。CREATE TABLE IF NOT EXISTS では増えないので ALTER TABLE で足す
ADDED_COLUMNS = {
    "users": {"password_hash": "TEXT", "created_at": "TEXT", "deleted": "INTEGER NOT NULL DEFAULT 0"},
    "items": {"sort_order": "INTEGER NOT NULL DEFAULT 0"},
    "products": {"description": "TEXT", "active": "INTEGER NOT NULL DEFAULT 1"},
    "sales": {"created_at": "TEXT"},
}


def migrate(conn: sqlite3.Connection) -> None:
    for table, cols in ADDED_COLUMNS.items():
        have = {r[1] for r in conn.execute(f"PRAGMA table_info({table})")}
        for name, decl in cols.items():
            if name not in have:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {name} {decl}")
    conn.commit()


def connect(path: str) -> sqlite3.Connection:
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.executescript(SCHEMA)
    migrate(conn)
    return conn
