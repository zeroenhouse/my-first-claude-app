"""商品URLから、利用者自身のアフィリエイトIDでリンクを作る（BYO-ID方式）。

Amazon・楽天は、運営会社が一括で受領して還元する形が規約で禁止されている
（Amazon 参加要件 6(g)・2(b)、楽天 パートナー規約）。そのため、ここでは
利用者が自分で取得したIDだけを使い、運営会社のIDは一切差し込まない。
IDが未登録のストアは、元のURLをそのまま返し「報酬なし」と表示する。
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from urllib.parse import parse_qsl, quote, urlencode, urlparse, urlunparse

AMAZON_HOSTS = {"www.amazon.co.jp", "amazon.co.jp", "amzn.asia"}
RAKUTEN_ITEM_HOST = "item.rakuten.co.jp"
YAHOO_HOSTS = {"store.shopping.yahoo.co.jp", "shopping.yahoo.co.jp"}

ASIN_PATTERNS = [
    re.compile(r"/dp/([A-Z0-9]{10})"),
    re.compile(r"/gp/product/([A-Z0-9]{10})"),
    re.compile(r"/gp/aw/d/([A-Z0-9]{10})"),
]
AMAZON_TAG_RE = re.compile(r"^[A-Za-z0-9_-]{1,64}-22$")
RAKUTEN_ID_RE = re.compile(r"^[0-9a-f]{8}\.[0-9a-f]{8}\.[0-9a-f]{8}\.[0-9a-f]{8}$")

# 元URLに残っている他人の計測パラメータ。利用者自身が貼ったURLから外す。
TRACKING_PARAMS = {"tag", "linkCode", "ref", "ref_", "creative", "creativeASIN",
                   "linkId", "camp", "ascsubtag", "scm", "sc2id", "sc_e"}


class LinkError(ValueError):
    pass


@dataclass(frozen=True)
class AffiliateIds:
    amazon_tag: str | None = None          # 例: myname-22
    rakuten_id: str | None = None          # 例: 1a2b3c4d.5e6f7a8b.1a2b3c4d.5e6f7a8b
    vc_sid: str | None = None              # バリューコマースのサイトID
    vc_pid: str | None = None              # バリューコマースのプログラムID（Yahoo!ショッピング）

    def validate(self) -> list[str]:
        errors = []
        if self.amazon_tag and not AMAZON_TAG_RE.match(self.amazon_tag):
            errors.append("AmazonのトラッキングIDは「〜-22」の形式です")
        if self.rakuten_id and not RAKUTEN_ID_RE.match(self.rakuten_id):
            errors.append("楽天アフィリエイトIDの形式が違います（xxxxxxxx.xxxxxxxx.xxxxxxxx.xxxxxxxx）")
        if bool(self.vc_sid) != bool(self.vc_pid):
            errors.append("バリューコマースはsidとpidを両方入れてください")
        elif self.vc_sid and not (self.vc_sid.isdigit() and self.vc_pid.isdigit()):
            errors.append("バリューコマースのsid・pidは数字です")
        return errors


@dataclass(frozen=True)
class GeneratedLink:
    store: str            # amazon / rakuten / yahoo / other
    original_url: str
    url: str
    monetized: bool       # 利用者のIDが入ったか
    note: str = ""


def detect_store(url: str) -> str:
    host = (urlparse(url).hostname or "").lower()
    if host in AMAZON_HOSTS:
        return "amazon"
    if host == RAKUTEN_ITEM_HOST:
        return "rakuten"
    if host in YAHOO_HOSTS:
        return "yahoo"
    return "other"


def _check_url(url: str) -> str:
    url = url.strip()
    parsed = urlparse(url)
    if parsed.scheme not in ("http", "https") or not parsed.hostname:
        raise LinkError("http(s)で始まる商品URLを入れてください")
    return url


def _strip_tracking(url: str) -> str:
    p = urlparse(url)
    query = [(k, v) for k, v in parse_qsl(p.query, keep_blank_values=True)
             if k not in TRACKING_PARAMS]
    return urlunparse(p._replace(query=urlencode(query), fragment=""))


def amazon_asin(url: str) -> str | None:
    path = urlparse(url).path
    for pattern in ASIN_PATTERNS:
        m = pattern.search(path)
        if m:
            return m.group(1)
    return None


def build_link(url: str, ids: AffiliateIds) -> GeneratedLink:
    url = _check_url(url)
    store = detect_store(url)

    if store == "amazon":
        asin = amazon_asin(url)
        if asin is None:
            raise LinkError("AmazonのURLから商品コード（ASIN）を読み取れません。商品ページのURLを入れてください")
        clean = f"https://www.amazon.co.jp/dp/{asin}"
        if not ids.amazon_tag:
            return GeneratedLink(store, url, clean, False, "AmazonのトラッキングIDが未登録です")
        return GeneratedLink(store, url, f"{clean}?tag={ids.amazon_tag}", True)

    if store == "rakuten":
        clean = _strip_tracking(url)
        if not ids.rakuten_id:
            return GeneratedLink(store, url, clean, False, "楽天アフィリエイトIDが未登録です")
        enc = quote(clean, safe="")
        link = f"https://hb.afl.rakuten.co.jp/hgc/{ids.rakuten_id}/?pc={enc}&m={enc}"
        return GeneratedLink(store, url, link, True)

    if store == "yahoo":
        clean = _strip_tracking(url)
        if not (ids.vc_sid and ids.vc_pid):
            return GeneratedLink(store, url, clean, False, "バリューコマースのID（Yahoo!ショッピング）が未登録です")
        link = ("https://ck.jp.ap.valuecommerce.com/servlet/referral?"
                + urlencode({"sid": ids.vc_sid, "pid": ids.vc_pid, "vc_url": clean}))
        return GeneratedLink(store, url, link, True)

    return GeneratedLink(store, url, url, False, "このストアは未対応です。報酬は発生しません")
