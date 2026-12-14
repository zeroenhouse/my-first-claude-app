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
    stripe_account TEXT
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
    clicks INTEGER NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS products (        -- 利用者自身の商品
    id INTEGER PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id),
    title TEXT NOT NULL,
    price_yen INTEGER NOT NULL,
    referral_percent INTEGER NOT NULL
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
    seller_debit_yen INTEGER, platform_loss_yen INTEGER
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
"""


def connect(path: str) -> sqlite3.Connection:
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.executescript(SCHEMA)
    return conn
