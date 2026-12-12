# ANYLINK: Product Data, Own-Product Selling, and Payout Infrastructure (as of 2026-12-12)

Method note: In this session, WebFetch could not reach any target host. affiliate-program.amazon.com, docs.stripe.com, webservice.rakuten.co.jp and blog.freshstore.com all failed DNS resolution because they are outside the session's allowed network domains. So every finding below comes from search-result summaries. Those summaries quote both official pages and third-party pages, and the official clause text and revision dates could not be read directly. Labels used below:
- **[確認]**: stated in a search-surfaced source, which is cited.
- **[二次情報]**: the only source is a third-party blog or aggregator.
- **[未確認]**: not verified in this session (background knowledge or an open question). Verify before relying on it.

Revision date: "page date" is the date shown in the search summary. If no date is given, the date is 未確認.

---

## A. Product data sources: fields, limits, eligibility, usage rights

### Takeaway
No major Japanese product-data API grants ANYLINK ownership of the data. Amazon (Creators API), Rakuten, Yahoo!/ValueCommerce and Keepa are all **licensed-only**, conditioned on affiliate participation, and restricted on redistribution. As of 2026, Amazon access also depends on ongoing referral sales. The only realistic owned assets are user-generated content (reviews and user-entered metadata), ANYLINK's own click/conversion logs, URL→identifier mappings ANYLINK derives itself (JAN/ASIN/item-code links), and open-licensed data (Open Food Facts under ODbL, which carries share-alike obligations).

### Cited Findings

**Amazon PA-API 5.0 → Creators API**
- [確認] Amazon's PA-API 5 documentation page carried a deprecation notice saying PA-API would be deprecated on May 15, 2026, and told developers to migrate to the Creators API. A later version of the docs says PA-API 5 has been deprecated and that PA-API calls now return HTTP 403 AccessDeniedException. — [PA-API 5 Deprecation Notice](https://webservices.amazon.com/paapi5/documentation/) (page date 未確認)
- [二次情報] Migration guides give April 30, 2026 as the deprecation date and May 15, 2026 as the shut-off date, attributed to an April 2026 notification email from Amazon. — [FreshStore blog](https://blog.freshstore.com/amazon-creators-api-pa-api-retirement/); [paapiplugin.com](https://paapiplugin.com/creators-api-vs-pa-api-v5-2026/); [WordPress.org support thread](https://wordpress.org/support/topic/pa-api-deprecation-by-jan-31-2026/). The WordPress thread's title mentions a different date, "Jan 31, 2026". **The sources conflict on dates.** The practical conclusion is the same either way: as of Dec 2026, PA-API is unusable and only the Creators API works.
- [二次情報] The Creators API uses OAuth 2.0 instead of AWS SigV4. Old PA-API keys do not work. New credentials are issued in Associates Central, and an approved Associates account is required. — [vorplabs](https://vorplabs.com/agent-tools/amazon-shopping-cli); [AntsData](https://antsdata.com/en/blogs/amazon-pa-api-alternatives-migrating-to-the-creators-api/)
- [二次情報] The access token is valid for 1 hour (expires_in 3600). Token requests are themselves rate-limited, so tokens should be cached. — [FreshStore Guides](https://guides.freshstore.com/article/745-amazon-creators-api)
- [二次情報, quoting Amazon docs] New credentials are limited to 1 request/sec and 8,640 requests/day for the first 30 days. Limits then rise with sales, and exceeding them returns HTTP 429. — [paapiplugin rate limits](https://paapiplugin.com/amazon-product-api-rate-limits-wordpress/); official concept page [Creators API Documentation (affiliate.amazon.co.jp)](https://affiliate.amazon.co.jp/creatorsapi/docs/en-us/concepts) (could not be read directly)
- **Sales requirement (conflicting sources):** Several guides say "10 qualifying sales in the past 30 days" — [imisofts](https://imisofts.com/blog/amazon-creators-api/); [affilicraft](https://affilicraft.com/guides/amazon-product-api/). By contrast, [keywordrush](https://www.keywordrush.com/blog/amazon-pa-api-associatenoteligible-error-is-there-a-new-10-sales-rule/) argues that the 10-sales figure does not appear in Amazon's own documentation. It quotes Amazon's text as "access is lost if there are no qualified referring sales for a consecutive 30-day period". The older PA-API rule of "3 qualifying sales within 180 days of signup" is **未確認** in this session (background knowledge only).
- The Creators API concept docs are also served on the Japan Associates domain (affiliate.amazon.co.jp), which implies Amazon.co.jp support. — [Creators API Documentation](https://affiliate.amazon.co.jp/creatorsapi/docs/en-us/concepts). Japan-specific rate limits and fields are 未確認.
- **Caching and usage rights (all 未確認):** the following is background knowledge from the old PA-API License / Associates Program Policies, not checked in this session. Price and availability must be refreshed or shown with a timestamp within 24 hours, other data may be stored for 24 hours, and images must be shown via Amazon's URLs rather than stored. Use for price comparison sites and redistribution to third parties is restricted. The Associates account is personal/business-specific, and transfer requires Amazon's consent. **Whether the current Creators API terms keep the same wording is 未確認.**

**Rakuten Web Service (楽天市場商品検索API)**
- [二次情報] In 2026 the API's endpoint domain and authentication method changed, so old sample code no longer works as written. Applications are registered on the Developer Dashboard after logging in as a Rakuten member, with settings such as app type and allowed IPs. — [issoh.co.jp](https://www.issoh.co.jp/tech/details/19877/)
- [確認, old information] Creating affiliate links from API data requires an affiliate ID (2007 article). — [Internet Watch 2007](https://internet.watch.impress.co.jp/cda/news/2007/01/17/14487.html)
- Clauses on caching, commercial use, credit display and redistribution: **未確認**. The terms page (webservice.rakuten.co.jp/guide/rule) could not be fetched. Background knowledge, not verified: the terms require a "Supported by Rakuten Developers" credit, allow commercial use in principle, prohibit redistribution to third parties, and allow the operator to change or suspend the service at its discretion.

**Yahoo!ショッピング Web API (商品検索 V3) / ValueCommerce**
- [確認] Since June 21, 2022, the 50,000 requests/day limit was replaced with a limit of 30 requests/minute per application ID. — [Yahoo!デベロッパーネットワーク changelog 2022-05-20](https://developer.yahoo.co.jp/changelog/2022-05-20-shopping294.html). Whether this is still the current limit is 未確認.
- [確認] Repeated heavy access to the same URL in a short time can lead to temporary blocking (guideline: 1 query/sec). Use requires agreeing to the Yahoo!デベロッパーネットワーク guidelines. — [v3 API一覧](https://developer.yahoo.co.jp/webapi/shopping/v3/); [ショッピング Web API](https://developer.yahoo.co.jp/webapi/shopping/)
- [二次情報] Using the API requires two keys: an application ID and a ValueCommerce affiliate ID. — [Qiita](https://qiita.com/yuuki-h/items/38f1cf541d211b14eb9c)
- Caching clauses: no official provision found. The only reference is a personal blog that caches results itself. — [kimagurenote](https://kimagurenote.net/kn/YJShopping) → **未確認**
- ValueCommerce product database API: terms and fields **未確認** (no information found).

**Keepa**
- [確認] Keepa describes its API as for commercial and professional use, with plans differing in request rate (tokens). — [Keepa API](https://keepa.com/api); [Keepa pricing](https://keepa.com/api/pricing)
- [二次情報] Terms dated 2026-08-27, as quoted by a third party: the key may be used through third-party software for your own account and internal business purposes. **Passing data to third parties, or building a product that supplies price history to others, requires Keepa's consent.** — [Apify listing](https://apify.com/mambalabs/keepa-price-history)
- [二次情報] Pricing is cited as from about €49/month (20 tokens/min) up to €2,499/month for the Business plan, with no free tier. — [sellersonar](https://sellersonar.com/blog/compare/keepa-pricing/); [revenuegeeks](https://revenuegeeks.com/software/keepa/api)
- ToS risk (inference): Keepa data is collected from Amazon, so a service that shows it to end users carries **double risk**: Keepa consent plus the Amazon Associates program policies.

**Copyright law in Japan and extraction of Open Graph / schema.org data**
- [二次情報, lawyer/vendor articles] Prices, stock status and numbers are facts and are not automatically copyrighted works. Product descriptions, reviews and photos can be copyrighted works. Article 30-4 allows non-enjoyment use within limits but excludes cases that unreasonably harm the copyright holder's interests. Article 47-5 covers minor incidental use when providing search or information-analysis results. Reposting scraped data as-is is not covered. Violating terms of use is a breach of contract and can lead to damages even where the copyright exceptions apply. — [弁護士ドットコム](https://article-archives.bengo4.com/detail/1041514/); [iplawnotes 2026-03-29](https://iplawnotes.com/post/2026/03/29/260329/); [pig-data](https://pig-data.jp/blog_news/blog/scraping-crawling/scrapinglaw/); [柳澤法律事務所](https://yanagisawa-lawoffice.com/platform-terms-scraping-restrictions/)
- Whether a terms-of-use prohibition overrides the Article 47-5 exception has not been settled; the same question appears unresolved in a 弁護士ドットコム consultation. — [弁護士ドットコム](https://article-archives.bengo4.com/detail/1041514/)

**Not researched in this session (all 未確認):** Awin, CJ, Impact, Rakuten Advertising, Admitad, Sovrn/Skimlinks product feeds; Google Merchant/Shopping content; Shopify Catalog API; GS1 Japan (GEPIR / JANコード統合商品情報データベース); Open Food Facts (background: ODbL, with share-alike obligations for databases); UPCitemdb; Barcode Lookup; Datafiniti; Rainforest API; Diffbot; Zinc.

### Inferences
- **Owned vs licensed-only classification (inference):**
  - Licensed-only, must not be resold or redistributed, may be lost when the contract or account ends, transfer on M&A needs consent: Amazon Creators API data (price, images, titles); Rakuten/Yahoo API responses; Keepa price history; affiliate network feeds (未確認, but this is industry practice).
  - Could become an owned asset: user-written reviews (subject to the license grant in ANYLINK's terms); ANYLINK's click, conversion and storefront composition data; the mapping table between JAN/ASIN/Rakuten item codes and identifiers ANYLINK creates itself (identifiers are facts, so copyright protection is weak, but the mapping can be treated as a trade secret or database); prices and facts that ANYLINK itself observes (but obtaining them in violation of terms creates contract risk).
  - Open but conditional: Open Food Facts (ODbL, 未確認). Derived databases must be released under the same license.
- Amazon's access condition ("no qualified sales in 30 days means access is lost") creates a **chicken-and-egg problem** when ANYLINK operates as one Associates account in the early stage. If each user's own Associates tag were used instead, the API credentials would also be per user, which does not fit ANYLINK's 80/20 revenue-share model (inference).
- The legally safest design for "paste a URL → product info" (inference): ① if an official API exists for the store, use the API and follow its display and refresh rules; ② otherwise, store only facts (name, price, JAN, availability); ③ link to images and descriptions rather than storing copies, or let the user add them; ④ do not fetch from sites whose terms prohibit scraping.

### Gaps
- The exact current Creators API terms (24h cache, display of price timestamp, price comparison rules, redistribution) could not be read; the official page fetch failed.
- Exact clause text of the Rakuten Web Service and Yahoo! terms on caching, redistribution and transfer.
- All affiliate-network feeds, the Google/Shopify catalogs, GS1 Japan, and the commercial databases listed above.

---

## B. Own-product selling and multichannel platforms (merchant of record)

### Takeaway
For selling physical goods in Japan, BASE, STORES and Shopify all make **the seller (the user) the legal seller**. Shopify Payments has the lowest card rates. BASE free plan costs about 6.6% + ¥40 and STORES free plan about 5.5% (+¥40 from Dec 2026). For ANYLINK, three paths exist. (1) Stripe Connect, with ANYLINK as the platform; the user remains the seller. (2) Link out to the user's own BASE/STORES/Shopify store. (3) For digital goods, a merchant-of-record service (Paddle / Lemon Squeezy, 未確認). Path (2) is the lightest load for a solo founder.

### Cited Findings
**Shopify (Japan)**
- [二次情報, dated 2026-11-30] Shopify Payments domestic card rates: Basic 3.55%, Grow 3.4%, Advanced 3.25%, Plus 2.9%. Amex and overseas-issued cards 3.80–3.90%. Monthly fees on annual billing: Basic ¥3,650, Grow ¥10,100, Advanced ¥44,000, Plus from ¥368,000. — [issoh.co.jp (2026年12月)](https://www.issoh.co.jp/column/details/17108/); [Shopify 日本 blog](https://www.shopify.com/jp/blog/credit-card-processing-fees)
- [二次情報] Transaction fees when using an external payment provider: Basic 2%, Grow 1%, Advanced 0.6%. From 2026-11-30, merchants can add Shopify Payments while keeping an external provider as primary; Shopify Payments transactions then carry an extra 1.25%. Domestic chargeback fee is ¥1,300 per case. — [ecsanbou](https://ecsanbou.jp/articles/news-global-shopify-payments-alongside-202612.html); [issoh.co.jp](https://www.issoh.co.jp/column/details/17108/)
- Conflicting figure: one article gives 5.0% for the Starter plan ([bindec](https://bindec.jp/media/555953130768/)); other articles do not list it.
- Collabs, Partner/Plus white label, Shopify Markets: **未確認**.

**BASE**
- [二次情報] Standard plan (free): payment fee 3.6% + ¥40 plus 3% service fee, about 6.6% + ¥40 in practice. Growth plan: ¥5,980/month with a 2.9% fee (another article gives ¥16,580/month on annual billing; sources disagree). Transfer fee ¥250, plus a ¥500 handling fee when the transfer is under ¥20,000. — [stockcrew](https://stockcrew.co.jp/insights/base-payment-method); [tools-online-system](https://tools-online-system.com/base-commission/); [stores.fun](https://stores.fun/magazine/articles/stores-base-hikaku)
- BASE API / BASE Partner terms: **未確認**.

**STORES**
- [二次情報] Free plan: 5.5% fee, with an announced change adding ¥40 per order from 2026-12-01 (older articles say 5%). Standard plan: 3.6%. Transfer fee ¥275. — [stores.fun](https://stores.fun/magazine/articles/stores-base-hikaku); [syncpiece](https://syncpiece.com/archives/1378); [amiche](https://amiche.co.jp/blog/stores-base-comparison/)

**Stripe (Japan / Connect)**
- [二次情報] Stripe Japan card rate is cited as 3.6% (no fixed fee). — [doany.ai](https://doany.ai/tools/stripe-fee-calculator/japan); [profitvana](https://www.profitvana.com/guides/stripe-fees-in-japan)
- [確認] Japanese consumption tax applies to some Stripe fees (Connect, Radar, some payment processing fees). — [Stripe Support: Taxes on Stripe fees in Japan](https://support.stripe.com/questions/taxes-on-stripe-fees-for-businesses-in-japan)
- [確認, global USD pricing] In the Connect "you handle pricing" model: $2/monthly active account + 0.25% of payout volume + $0.25 per payout. — [Stripe Pricing](https://stripe.com/pricing). The JPY Japan rate card (whether it is ¥250 per payout, for example) is **未確認**.
- [確認] Payouts in Japan need a domestic bank account (no SWIFT), with katakana account-holder name. For sole proprietors, a name mismatch can block payouts. Japan Post Bank (ゆうちょ) cannot receive payouts for connected accounts under a platform outside Japan. Express hosted onboarding shows validation errors itself; with Custom accounts the platform must handle them. — [Stripe: Add a bank account for payouts in Japan](https://support.stripe.com/questions/add-a-bank-account-for-payouts-in-japan); [Can I receive payouts to Japan Post Bank?](https://support.stripe.com/questions/can-i-receive-payouts-to-japan-post-bank); [Getting started in Japan](https://support.stripe.com/questions/getting-started-in-japan)
- [確認] Stripe changelog 2026-04-22 (Dahlia): Japan added as a cross-border destination for Global Payouts recipient bank accounts. — [Stripe changelog](https://docs.stripe.com/changelog/dahlia/2026-04-22/cross-border-payouts-new-countries) (summary only; body not read)
- [確認] 2026-01-28 changelog: PayPay onboarding for Accounts. — [Stripe changelog](https://docs.stripe.com/changelog/clover/2026-01-28/accounts-paypay-onboarding.md)

**Not researched (未確認):** Gumroad (Japan payout support, fees); Lemon Squeezy; Paddle (MoR); Payhip; Sellbrite; CROSS MALL; ネクストエンジン; bulk listing to Rakuten/Amazon; AliExpress dropshipping, Spocket, Zendrop; current status of もしもドロップシッピング. Background knowledge only, not verified: Paddle, Lemon Squeezy and Gumroad (since 2025) act as merchant of record and handle tax; the creator is the licensor. This needs official confirmation.

### Inferences
- **Who is the seller:** with Shopify, BASE and STORES the store owner (the user) is the seller (inference; matches each platform's terms structure but not checked against the terms). With Stripe Connect, the connected account (the user) is the seller and ANYLINK is the platform; under Japanese law, ANYLINK's responsibilities as platform are a separate question (inference). With a merchant of record (Paddle etc.), the MoR is the legal seller to the buyer (未確認).
- In Japan, if a platform collects payment on behalf of sellers and then pays them out, it must be assessed whether this counts as 資金移動業 / 収納代行 under the Payment Services Act; with Stripe Connect, Stripe holds the funds, which reduces this risk (inference, needs legal check).
- For a solo-founder MVP, "integrate the user's existing BASE/STORES/Shopify store via link or API" is far lighter than building payment and fulfilment in-house (inference).

### Gaps
- The JPY Connect rate card for Stripe Japan; whether Express accounts are available to individuals (sole proprietors) in Japan (official confirmation).
- MoR terms and Japan support for Gumroad, Lemon Squeezy, Paddle and Payhip.
- All multichannel and dropshipping tools.

---

## C. Payout rails (JPY to many Japanese individuals, and receiving foreign currency)

### Takeaway
For JPY payouts to Japanese individuals, **bulk transfers from a corporate account at an internet bank** are the cheapest: GMOあおぞらネット銀行 is ¥100 per transfer to other banks from 2026-08-17 (¥99 for members of the ¥500/month plan), and free to accounts at the same bank. PayPal is unsuitable because Japanese personal accounts cannot withdraw their balance. Stripe Connect becomes realistic if ANYLINK also uses it for payments, but the JPY rate card is 未確認. For receiving foreign affiliate income, Wise (batch payments have no extra fee; USD→JPY conversion estimated at about 0.3–0.75%) is a strong candidate.

### Cited Findings
**Japanese bank transfers**
- [二次情報, dated 2026-08] GMOあおぞらネット銀行: from 2026-08-17, transfers from corporate and sole-proprietor accounts to other banks were cut from ¥130 to ¥100 per transfer. Transfers to GMOあおぞら accounts remain free. With the corporate-only "振込料金とくとく会員" plan (¥500/month), the fee is ¥99 per transfer. — [創業手帳 news 2026-08](https://sogyotecho.jp/news/gmo-aozora-202608/); [創業手帳](https://sogyotecho.jp/gmo-aozora-aozoraprime/)
- [確認, old version] GMOあおぞら API spec (for individual and sole-proprietor accounts, v1.8.0, last updated 2021-07-12) lists APIs for pre-checking transfer fees and for bulk transfers (総合振込). The corporate API spec and API usage fees are 未確認. — [api-spec-indivisual.pdf](https://gmo-aozora.com/business/service/pdf/api-spec-indivisual.pdf)
- [二次情報] Example via a third-party service: freee振込 charges a flat ¥220 (tax incl.) per transfer to other banks. — [freee support](https://support.freee.co.jp/hc/ja/articles/54375170269849)
- [二次情報] 住信SBIネット銀行 changed its trade name to **ドコモSMTBネット銀行** on 2026-08-03. One article says corporate transfers to other banks became ¥100 from 2026-10-01; older articles give ¥145 (¥130 with the preferential program). — [創業手帳 振込手数料比較](https://sogyotecho.jp/bank-transfer-charge/); [kaisha-setsuritsu](https://kaisha-setsuritsu.co.jp/houjin_kouza-netbank-ichiran/) (**the ¥100 figure has only one source; 要確認**)
- [二次情報, conflicting] PayPay銀行 corporate transfers to other banks: ¥145 or ¥160 depending on the source; same-bank ¥55. — [houjinaccount](https://houjinaccount.com/account/transferfee-compare/); [keiri-tools (2026年10月更新)](https://keiri-tools.com/column/furikomi-tesuryo-hikaku/)
- [二次情報] 楽天銀行 corporate: to other banks ¥150 under ¥30,000 and ¥229 at ¥30,000 or more; same-bank ¥52. — [web-matching](https://financing.web-matching.com/sumishin-sbi-net-bank-rakuten-bank-comparison/); [keiri-tools](https://keiri-tools.com/column/furikomi-tesuryo-hikaku/)
- Whether these banks charge separately for API-initiated transfers, and API contract terms: **未確認** for all. sunabar (GMOあおぞら sandbox): not researched.

**PayPal Payouts (Japan)**
- [確認] Japan is "Fully localized" for Payouts (payouts can be sent, and recipients can withdraw in JPY). — [PayPal Developer: Countries and supported features](https://developer.paypal.com/docs/payouts/standard/reference/country-feature/)
- [確認] Japanese personal accounts are issued as prepaid payment instruments, so their balance **cannot be withdrawn to a bank account**. Japan's statutory cap is ¥1,000,000 per transaction. Unclaimed payouts are returned after 30 days. JPY has no decimal units. — [PayPal Payouts Terms (JP)](https://www.paypal.com/jp/legalhub/paypal-payouts-agreement?locale.x=en_JP); [PayPal User Agreement JP (2025-01-13版)](https://www.paypalobjects.com/marketing/ua/pdf/JP/en/ua-011325.pdf?locale.x=en_JP)
- Payouts fee schedule: 未確認.

**Wise**
- [二次情報] Batch payments have no extra fee (same cost as individual transfers) and support up to 1,000 recipients per CSV. — [gigapay 2026](https://www.gigapay.com/blog/paypal-and-wise-batch-payouts-vs-a-merchant-of-record); [statrys](https://statrys.com/reviews/open-wise-business-account)
- [確認] SWIFT transfers to Japan require at least ¥1,000,000. Over ¥1,000,000, selecting a domestic recipient means the transfer is paid out domestically at a lower fee. The SWIFT flat fee from a JPY balance is ¥181.75. — [Wise Help: Sending money to Japan with Swift](https://wise.com/help/articles/2969216/sending-money-to-japan-with-swift)
- [二次情報, conflicting] USD→JPY conversion cost: one user measured about 0.31% (March 2026), while another article estimates 0.6–0.75% plus about ¥80 fixed. — [note (2026-03)](https://note.com/tenpa_freedom/n/na6630764ae66?hl=en); [Japan Handbook](https://japanhandbook.com/wise-vs-paypal-for-freelance-invoices-in-japan-true-cost-per-%C2%A5100000-received/)

**Stripe Connect payouts**: see section B. Japan was added as a Global Payouts destination on 2026-04-22 — [Stripe changelog](https://docs.stripe.com/changelog/dahlia/2026-04-22/cross-border-payouts-new-countries).

**Not researched (未確認):** Payoneer (JPY withdrawal fee), Tipalti, Trolley, Airwallex Japan (JPY payouts, receiving accounts), JPY payouts on the Wise Platform API, FX margins at Japanese banks.

### Inferences
- **Payout cost estimate (inference):** paying 1,000 people per month through GMOあおぞら bulk transfers to other banks costs about ¥100,000/month (¥99–100 per transfer). Recipients with GMOあおぞら accounts cost ¥0. Setting a minimum payout (e.g. ¥1,000–¥5,000) and carrying smaller balances forward keeps fees below a few percent of each payout (inference).
- **Legal (inference, needs legal check):** if ANYLINK receives affiliate revenue and pays 80% to users, the payments are fee/commission payments. ANYLINK must consider withholding tax (as a rule, ordinary affiliate commissions to individuals are not subject to withholding, 未確認), 支払調書 statements, invoice-system handling of payments to non-registered businesses, and whether holding user balances counts as 資金移動業 under the Payment Services Act.
- **Receiving foreign currency (inference):** receive USD/EUR in a Wise Business account in local-currency details, convert in bulk to JPY, then send to ANYLINK's own Japanese bank account. Converting directly at a Japanese bank usually costs a ¥1/USD-class spread (TTS/TTM), so Wise is cheaper in most cases (background knowledge, 未確認).
- A sensible structure: use Stripe Connect when ANYLINK also handles payment for users' own product sales, and use bank bulk-transfer APIs for affiliate distributions (inference).

### Gaps
- Each bank's corporate API (bulk transfers) contract terms, usage fees, and whether API transfer fees equal normal fees.
- Payoneer, Tipalti, Trolley and Airwallex fees and Japan JPY support.
- The Japan Stripe Connect payout fee (whether it is ¥250, etc.).
- Domains to allow for future verification: affiliate-program.amazon.com / affiliate.amazon.co.jp, webservice.rakuten.co.jp, docs.stripe.com, stripe.com/jp, gmo-aozora.com, developer.yahoo.co.jp, keepa.com, wise.com, payoneer.com, airwallex.com.
