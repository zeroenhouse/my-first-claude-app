# Universal purchase (共通購入) infrastructure and affiliate compatibility for ANYLINK (as of 2026-12-12)

Method note: about 15 searches, mostly through the search tool's summaries. Direct fetches of rye.com and ucp.dev failed because this session's network does not allow those hosts. Many cited pages are vendor blogs or secondary sources. Where a finding rests on a vendor or secondary source, it is labeled. Evidence levels: L1 = public mention or news; L2 = terms or spec or official docs; L3 = company confirmation (none obtained in this pass).

## Q1. Universal checkout / agentic commerce APIs: what exists, and does it work for a Japanese company and Japanese buyers?

### Takeaway
As of December 2026 every major universal or agentic checkout rail is still US-centric. Rye ships to US addresses only. Google UCP checkout covers the US, Canada and Australia. Shopify's agentic checkout through Google, ChatGPT and Copilot requires selling to US (or US/CA/AU) buyers. ChatGPT Instant Checkout has reportedly been scaled back to merchant-site checkout. None of these rails offers Japanese buyers a level-A purchase on Amazon.co.jp, Rakuten or Yahoo! Shopping. Meta's Shopify agentic checkout may include Japan, but that rests on one unverified third-party source.

### Cited Findings
**Rye (Universal Checkout API)**
- The API takes a product URL plus the buyer's identity and tokenized payment, then places the order on the merchant's site. On Amazon, Universal Checkout places orders through Rye's own Amazon account, while the Sync API uses the developer's Amazon Business account. (L2, Rye docs) — [Rye API comparison](https://rye.com/docs/api-v2/api-comparison)
- Rye names direct routes for Amazon, Shopify and Best Buy. A third-party directory says some checkouts are completed by AI browser automation. (L1) — [Agentic Index: Rye](https://agenticindex.io/vendors/rye); [Rye whitepaper](https://rye.com/blog/whitepaper-universal-checkout-api-agentic-commerce)
- Shipping is US-only. Rye's docs list "US-only shipping" as a limitation, and orders to international addresses fail at checkout. Only physical products are supported. (L2) — [Rye llm-context](https://docs.rye.com/llm-context.md); [Rye developer notes](https://docs.rye.com/api-v2/developer-notes)
- Universal Checkout reportedly costs $149/month, with the first month free. (L1, third party) — [Agentic Index](https://agenticindex.io/vendors/rye)
- Rye's own blog says the API plumbing to pass affiliate context through universal checkout is "the next layer that needs to be built". That means no documented affiliate pass-through exists today. (L1, vendor blog; fetching the page failed, so this comes from the search summary) — [Rye: Affiliate Commissions in Agentic Commerce](https://rye.com/blog/agentic-commerce-affiliate-commissions)
- Rye has also published a comparison of its checkout with Amazon "Buy for Me". (L1) — [Rye blog: Amazon Buy for Me](https://rye.com/blog/amazon-buy-for-me)

**Google Universal Commerce Protocol (UCP) / AI Mode checkout**
- UCP launched on January 11, 2026. Target and Walmart enabled UCP checkout in Gemini and AI Mode the same day, and Shopify was named among the first enablers. (L1) — [Search Engine Land](https://searchengineland.com/google-expands-universal-commerce-protocol-and-launches-new-agentic-shopping-tools-478113); [eMarketer](https://www.emarketer.com/content/google-brings-checkout-ai-mode-races-rivals-agentic-commerce)
- On May 5, 2026, UCP checkout expanded to main Search results, with Wayfair live first. At Google Marketing Live 2026, Google named Nike, Sephora, Target, Walmart, Wayfair and Shopify merchants as coming. (L1) — [PPC Land](https://ppc.land/google-brings-ucp-checkout-out-of-ai-mode-into-main-search-results/); [The Keyword](https://www.thekeyword.co/news/google-ucp-checkout-main-search)
- BigCommerce stores became eligible in December 2026. (L1) — [Yahoo Finance / Commerce release](https://finance.yahoo.com/technology/ai/articles/commerce-enables-bigcommerce-merchants-integrate-210500437.html)
- Geography: Google's Merchant Center help page limits the feature to products eligible in the US, Canada and Australia. A November 2026 cross-border guide says Japan is not covered and no timeline has been announced. (L2 + L1) — [Google Merchant Center Help](https://support.google.com/merchants/answer/16837055?hl=en); [LEAP cross-border guide](https://www.leap.site/en/ec-guide/cross-border/google-universal-cart-ucp-cross-border-status/)

**OpenAI ACP / ChatGPT Instant Checkout**
- OpenAI and Stripe launched ACP and Instant Checkout in September 2025, starting with single-item US purchases from select merchants. (L2) — [OpenAI: Buy it in ChatGPT](https://openai.com/index/buy-it-in-chatgpt/); [Stripe newsroom](https://stripe.com/newsroom/news/stripe-openai-instant-checkout)
- Secondary sources report that OpenAI later scaled Instant Checkout back and moved checkout to merchants' own sites, keeping discovery inside ChatGPT. (L1, secondary; not confirmed against OpenAI) — [Lengow](https://blog.lengow.com/chatgpt-wanted-to-become-the-worlds-biggest-shop); [Checkout.com](https://www.checkout.com/blog/openai-agentic-commerce-shift)
- OpenAI's merchant fee has been described as affiliate-like, around 2%, citing Altman's Stratechery interview. (L1, secondary; rate unconfirmed) — [getchatads](https://www.getchatads.com/blog/chatgpt-checkout-affiliate-revenue/); [MediaPost](https://www.mediapost.com/publications/article/409596/chatgpt-instant-checkout-to-make-attribution-easie.html)

**Shopify (Catalog API / Agentic Storefronts / Checkout Kit)**
- Shopify Agentic Storefronts: checkout through Google AI Mode and Gemini is rolling out to buyers in the US, Canada and Australia and needs Google Merchant Center. ChatGPT and Copilot require the store to sell to US buyers. (L1–L2, via Shopify help content cited by third parties) — [taskfordaniel channel guide (Oct 2026)](https://taskfordaniel.com/guides/shopify-agentic-storefronts-channels/); [Shopify blog](https://www.shopify.com/blog/how-agentic-commerce-works)
- Meta agentic checkout runs in "supported countries". One third-party guide lists the US, Canada, Mexico, Brazil, Japan and Singapore, while another says 11 countries. These are unreconciled. (L1, conflicting) — [taskfordaniel](https://taskfordaniel.com/guides/shopify-agentic-storefronts-channels/); [webtoffee](https://www.webtoffee.com/blog/shopify-agentic-storefronts/)
- The Catalog API reportedly opened to any developer without approval in June 2026 (Spring '26 Edition), and the legacy Global Catalog REST API was retired on November 2, 2026. (L1, third party) — [anatta.io](https://anatta.io/agentic-commerce/shopify/); [turva.dev](https://turva.dev/blog/what-shopify-changed-for-agent-shopping)

**Card-network agent rails (Visa Intelligent Commerce, Mastercard Agent Pay)**
- Both launched in April 2025. Visa Intelligent Commerce Connect, which lets merchants accept agent payments, was announced on April 8, 2026. Visa's Trusted Agent Protocol, built with Cloudflare, handles agent identity. (L1) — [paymentnavi](https://paymentnavi.com/en/payment-en/187462.html); [c9group](https://c9group.dev/en/articles/agentic-payments-visa-mastercard-stripe-ai-agents); [ATXP comparison](https://atxp.ai/blog/mastercard-agent-pay-stripe-acp-visa-x402-comparison-2026/)
- Visa "Agentic Ready" is reportedly expanding to APAC including Japan in 2026, with pilots at 85+ banks in 10 APAC regions. This is secondary and not verified with Visa. (L1) — [paymentnavi](https://paymentnavi.com/en/payment-en/187462.html)
- These are payment-credential rails. They do not place orders at stores, so a merchant-side integration (UCP, ACP or the merchant's own API) is still required.

**Amazon "Buy for Me" and the Amazon v. Perplexity (Comet) case**
- March 10, 2026: N.D. Cal. Judge Maxine Chesney granted Amazon a preliminary injunction barring Comet from accessing password-protected Amazon accounts, finding access "without authorization". (L1, news) — [CNBC](https://www.cnbc.com/2026/03/10/amazon-wins-court-order-to-block-perplexitys-ai-shopping-agent.html); [GeekWire](https://www.geekwire.com/2026/judge-blocks-perplexitys-ai-bot-from-shopping-on-amazon-in-early-test-of-agentic-commerce/)
- August 4, 2026: the Ninth Circuit vacated the injunction, reasoning that users, not Perplexity, accessed Amazon's systems. (L1) — [Search Engine Journal](https://www.searchenginejournal.com/amazon-wins-preliminary-injunction-against-perplexitys-comet/569256/); [techjournal.org](https://techjournal.org/perplexity-comet-amazon-court-win)
- November 30, 2026: the court dismissed the federal CFAA claims over the desktop browser, but the iOS claim, the California computer-fraud claim and the contract-interference claim proceed. The case continues. (L1) — [eWeek](https://www.eweek.com/news/amazon-perplexity-comet-ios-cfaa-ruling/); [MediaPost](https://www.mediapost.com/publications/article/419778/); [Wisevoter](https://wisevoter.com/world/us/2026/12/01/amazon-perplexity-comet-lawsuit-proceeds)
- A blog reports that Amazon added an Agent Policy to its seller Business Solutions Agreement (February 2026, effective March 4, 2026), and that automated systems are expected to self-identify in the user-agent string. (L1, secondary) — [getchatads](https://www.getchatads.com/blog/amazon-associates-operating-agreement-ai-apps/)

### Inferences
- Amazon Pay, 楽天ペイ, PayPay and Shop Pay: no new 2026 evidence was gathered. By design they are wallets that a buyer uses on a merchant's own site. They do not let a third party place orders on Amazon.co.jp or Rakuten Ichiba. Amazon Pay lets a buyer pay on non-Amazon merchant sites with their Amazon account, which is the reverse of what ANYLINK needs. This is from background knowledge and needs L2 confirmation from each provider's docs.
- Firmly.ai, Henry Labs, Bolt, PayPal agentic commerce and Stripe Shared Payment Tokens were not researched in this pass because of the call budget. The structural pattern is the same: they enable checkout on merchants that opted in (Shopify, US DTC brands). They are not rails into Japanese marketplaces.
- For a Japanese company serving Japanese buyers, level A through universal checkout is realistic only for opted-in merchants (Shopify stores on supported channels, AliExpress dropshipping, possibly eBay partners). For Amazon.co.jp, Rakuten and Yahoo! Shopping, the realistic ceiling is B/C (redirect) or D (link).
- The Comet case shows that an agent placing orders inside a user's logged-in Amazon session carries live litigation risk, even after the Ninth Circuit ruling. A Japanese startup should not build on that path.

### Gaps
- Official UCP spec text: ucp.dev and Rye pages were blocked in this session. Allow those hosts and re-fetch.
- Firmly.ai, Henry Labs, Bolt, PayPal, Stripe SPT and Shop Pay: country eligibility for Japanese companies was not researched.
- Whether Amazon "Buy for Me" is available in Japan and how it works was not found.
- Whether 楽天ペイ or PayPay have any agentic or third-party order APIs was not found.

## Q2. Official ordering APIs per store, and merchant of record

### Takeaway
Of the target stores, only eBay (Buy/Order API, partner-only and approval not guaranteed) and AliExpress (dropshipping API, orders created unpaid) are confirmed to offer official third-party order placement. Amazon, Rakuten and Yahoo! Shopping have no public ordering API for third parties. Rakuten explicitly prohibits bot or automated orders.

### Cited Findings
- **eBay:** most Buy APIs are limited release, and production use is "intended for eBay partners only" through eBay Partner Network (EPN). Approval is not guaranteed. The Order API is limited to developers approved by business units and requires a business-case review and signed contracts. Order v1 covers member checkout and v2 covers guest checkout. (L2) — [eBay Buy API requirements](https://developer.ebay.com/api-docs/buy/static/buy-requirements.html); [eBay Order API](https://developer.ebay.com/api-docs/buy/static/api-order.html); [Order API v1 overview](https://developer.ebay.com/api-docs/buy/order_v1/overview.html)
- **AliExpress:** the Open Platform dropshipping API offers order management and a create-order call. Third-party plugin docs say orders are created unpaid ("awaiting payment") and buyers cannot cancel through the API. AliExpress lists 16 API services for dropshippers, and developers must apply and pass a simulation test. (L1, third party; official docs not retrieved) — [ae_sdk GitHub](https://github.com/moh3a/ae_sdk); [Webkul doc](https://wpdoc.webkul.com/woocommerce-aliexpress-dropship/aliexpress-dropship/place-orders-api.html); [AliDrop guide](https://www.alidrop.co/blogs/aliexpress-dropshipping-center)
- **Rakuten Ichiba:** Rakuten's safety page says automated orders by bots and similar tools are prohibited. (L2, Rakuten site) — [楽天市場 安心・安全](https://event.rakuten.co.jp/anshin/security/caution/)
- **Amazon:** apart from Rye's route through its own Amazon account or a customer's Amazon Business account, no ordering API for third parties was found. (L2, Rye docs) — [Rye API comparison](https://rye.com/docs/api-v2/api-comparison)

### Inferences
- **Merchant of record.** With eBay and AliExpress APIs, the seller or marketplace remains the merchant of record. With the dropshipping API the API user (ANYLINK) is the buyer, which effectively makes ANYLINK a reseller or purchase agent toward the end user. With Rye on Amazon, Rye's account is the buyer of record. That points to Rye acting as purchasing agent, which conflicts with Amazon Associates eligibility (see Q4).
- **Walmart and Etsy.** No consumer-ordering API for third parties was found. Walmart is reachable through UCP and Gemini in the US only. Japanese buyers would be at level D (or C).
- **Yahoo! Shopping (Japan).** Not researched. LY Corporation's Store API is a seller-side API, so a public buyer-side order API for third parties is unlikely (unverified).

### Gaps
- Official AliExpress Open Platform docs, plus whether AliExpress dropshipping orders earn AliExpress Portals affiliate commission.
- Yahoo! Shopping, Walmart and Etsy buyer-API terms were not checked.

## Q3. Proxy-buying / cross-border services and affiliate programs

### Takeaway
Buyee and ZenMarket run their own affiliate or referral programs, which pay on the proxy service's own fees and sign-ups. Whether the underlying store's affiliate program (Rakuten, Amazon) credits proxy-agency orders is undocumented publicly. A September 2026 audit found that many proxy programs' conditions are not published.

### Cited Findings
- **ZenMarket:** its affiliate program pays up to ¥150 per new subscriber and up to ¥50 per product purchased by referred users (ZenMarket blog, about 2023). (L2-ish, company blog) — [ZenMarket affiliate](https://zenmarket.jp/en/blog/post/11835/zenmarket-affiliate-program-japan)
- **Buyee:** the program is listed on ASPs and VigLink with approval "Open". It runs a friend-referral scheme paid in coupons. An audit could not confirm the advertiser terms. (L1) — [VigLink Buyee](https://www.viglink.com/merchants/224766/buyee-affiliate-program); [GitHub audit 2026-09-15](https://github.com/muras3/poc_proxycost/pull/155)
- **FROM JAPAN:** confirmed through a third-party database as a Rakuten LinkShare advertiser. Its conditions are unpublished. (L1) — [GitHub audit](https://github.com/muras3/poc_proxycost/pull/155)

### Inferences
- For overseas buyers, proxy services can achieve level B/C (paste a URL and the proxy buys), with commission coming from the proxy's own program rather than the store's. For ANYLINK's Japanese buyers buying overseas (the reverse direction), forwarding services such as Tenso and Shipito are not purchase agents, so the buyer still registers at each store (level C/D).

### Gaps
- Tenso/転送コム, Shipito, Bunjang Global, Taobao/Tmall Global and Coupang: partner programs not researched.
- No source states whether Rakuten Affiliate or Amazon Associates credits orders placed by proxy agents.

## Q4. Affiliate attribution compatibility (Amazon Associates, Rakuten, networks, agentic protocols)

### Takeaway
No agentic or universal-checkout protocol has a confirmed, standardized affiliate-attribution mechanism with payout. Rye says it is not built yet. For UCP, sources conflict over whether an optional attribution object exists. ACP/ChatGPT has moved checkout back to merchants, which breaks click-based tracking. Amazon Associates excludes purchases by the Associate or their household. Orders placed through an intermediary's own Amazon account (Rye) therefore cannot be assumed to earn ANYLINK commission.

### Cited Findings
- **Rye:** affiliate-context pass-through is "the next layer that needs to be built". (L1, vendor) — [Rye blog](https://rye.com/blog/agentic-commerce-affiliate-commissions)
- **UCP:** one guide says UCP has an optional checkout "attribution" object (campaign ID, click ID, source/medium) that is copied to the order as a read-only snapshot. Other sources say the spec makes no attempt to solve affiliate attribution, and that nothing assigns credit between an affiliate and a UCP checkout. (L1, conflicting; official spec not retrieved) — [ceaksan UCP explainer](https://ceaksan.com/en/ucp-universal-commerce-protocol-agentic-commerce); [Siren Affiliates](https://www.sirenaffiliates.com/blog/google-ucp-affiliate-program); [The Ad Firm](https://www.theadfirm.net/affiliate-marketing-in-the-age-of-google-checkout-does-the-model-survive); [usehardal](https://usehardal.com/blog/agentic-commerce-protocols-mcp-acp-ucp-ap2)
- A promotional site claims UCP carries a signed agent-identity token for affiliate tracking. Other sources do not support this, so treat it as unreliable. — [theuniversalcommerceprotocol.com](https://theuniversalcommerceprotocol.com/ucp-affiliate-tracking-cookieless-ai-agents/)
- **ACP/ChatGPT:** with merchant-controlled checkout, standard affiliate links are generally not part of the flow, and brands rely on discount codes and their own analytics. (L1) — [Aspire](https://www.aspire.io/blog/affiliate-marketing-agentic-commerce); [Lengow](https://blog.lengow.com/chatgpt-wanted-to-become-the-worlds-biggest-shop)
- **Amazon Associates:** purchases by the Associate or their household, or through their own links, are not eligible for commission. The April 14, 2026 Operating Agreement update reportedly ended "halo" (non-linked item) commissions. No explicit AI-agent ban was found in the agreement. (L1 secondary summaries of L2 text) — [getchatads](https://www.getchatads.com/blog/amazon-associates-operating-agreement-ai-apps/); [conductatlas OA](https://conductatlas.com/platform/amazon-associates/amazon-associates-operating-agreement/); [Substack: Associates changes 2026](https://thrivewithcarrie.substack.com/p/amazon-just-gutted-the-affiliate)
- **Rakuten Affiliate:** the merchant pays commission once the order and payment are confirmed. No clause on proxy or automated orders was found. Separately, bot orders are prohibited on Ichiba. (L2/L1) — [楽天市場 安心・安全](https://event.rakuten.co.jp/anshin/security/caution/); [楽天アフィリエイトスタッフブログ](https://plaza.rakuten.co.jp/affiliatestaff/diary/202202240001/)
- Affiliate commentators recommend unique codes and server-side or API-level tracking, because cookies and URL parameters do not survive agent checkout. (L1) — [Siren Affiliates](https://www.sirenaffiliates.com/blog/google-ucp-affiliate-program); [rexultz](https://rexultz.com/blog/agentic-checkout-affiliate-click-2026/)

### Inferences
- **Per-referrer payout.** ANYLINK cannot rely on network attribution through agentic rails. The viable designs are: (a) level B/D redirect with ANYLINK's own affiliate tag, where commission comes in and ANYLINK splits it internally by its own referrer ID; or (b) direct brand deals with Shopify merchants or Impact/Awin/CJ advertisers that accept server-to-server (S2S) postbacks or unique codes for API-placed orders. Option (b) needs L3 confirmation per advertiser.
- **Amazon via Rye.** Rye's account is the buyer of record, so any Associates link ANYLINK generated would not be "clicked" by the end user in a qualifying session. Treat Amazon commission on Rye-placed orders as "no / unknown" pending L3 confirmation from Rye.

### Gaps
- Official UCP and ACP spec text on attribution or referral fields, and Shopify Collabs or Impact/Awin/CJ policy on API- or agent-placed orders: none retrieved.
- Whether Rye shares any commission or rebate with developers: not found.

## Q5. Browser-extension (autofill / Honey-style) approach

### Takeaway
Autofill (level C) is legitimate. Injecting or replacing affiliate tags without user benefit is now prohibited by Chrome Web Store policy (March 2025) and is the subject of ongoing litigation and network sanctions against Honey. An ANYLINK extension must never overwrite other referrers' tags.

### Cited Findings
- The Chrome Web Store affiliate policy was updated on March 11, 2025. Affiliate links, codes or cookies may be included only when they give a direct user benefit tied to the extension's core function, and injecting affiliate links without related user action and tangible benefit is not permitted. (L2 via secondary quotes) — [Yahoo Tech on Google policy](https://tech.yahoo.com/computing/articles/google-reacts-questionable-shopping-chrome-140028481.html); [ExtensionStart](https://extensionstart.com/blog/honey-extension-scandal-explained/)
- A class action filed December 29, 2024 alleges Honey replaced creators' affiliate IDs with PayPal's. The motion to compel arbitration was denied. Reports of a November 2025 dismissal and a June 22, 2026 ruling that claims survive are unreconciled. Ten named plaintiffs were listed by January 2026. (L1) — [PPC Land: arbitration denied](https://ppc.land/paypal-fails-to-compel-arbitration-in-honey-affiliate-commission-lawsuit/); [PPC Land: suit proceeds](https://ppc.land/honey-loses-7-000-merchants-as-judge-lets-creator-lawsuit-proceed/); [Wikipedia: PayPal Honey](https://en.wikipedia.org/wiki/PayPal_Honey)
- Awin confirmed policy violations and suspended payments to Honey. Rakuten Advertising removed Honey. Honey's Chrome users fell from 20M+ to about 13–14M. (L1) — [PPC Land: Awin](https://ppc.land/awin-confirms-honey-violated-affiliate-policies-suspends-payments/); [Affiverse](https://www.affiversemedia.com/paypal-honey-lawsuit-reveals-systematic-secret-tab-mechanism-and-detection-evasion-tactics/)

### Inferences
- An ANYLINK extension that only autofills address and payment on a page the user opened from an ANYLINK link is compliant. Tag injection on organic visits is not. Rakuten's bot-order prohibition means the extension must not auto-submit orders.

### Gaps
- Japanese-law angle on tag overwriting (e.g., Unfair Competition Prevention Act) was not researched.

## Q6. Multi-store unified cart today, and the deliverable matrix

### Takeaway
Legal multi-store carts exist only where the merchants opted in: Google's UCP "universal cart" (US/CA/AU), Shopify's agentic checkout channels and Rye (US-only), with each merchant as merchant of record. None covers Japanese buyers or Japanese marketplaces. For Japan, a "unified cart" would have to be a link-out list (D) or a purchase-agency model in which ANYLINK becomes the buyer (A for the user, but ANYLINK takes merchant-of-record or agent liability and store-affiliate eligibility becomes doubtful).

### Cited Findings
- Google Universal Cart and UCP do not cover Japan as of November 2026. — [LEAP](https://www.leap.site/en/ec-guide/cross-border/google-universal-cart-ucp-cross-border-status/)
- Rye is US-only and places Amazon orders through its own account. — [Rye docs](https://docs.rye.com/api-v2/developer-notes); [Rye API comparison](https://rye.com/docs/api-v2/api-comparison)

### Matrix (Japanese company, Japanese buyers; max achievable level today)

| Store | Method | Max level | Affiliate survives? | Evidence |
|---|---|---|---|---|
| Amazon.co.jp | Associates link (redirect) | D (C with an autofill extension; Amazon login keeps address and payment, so effectively B for existing Amazon users) | Yes (standard Associates, Japan program) | L2 (OA terms via secondary) |
| Amazon.co.jp | Rye / universal checkout | Not available (Rye is US-only) | No / unknown | L2 |
| Amazon.co.jp | Agent driving the user's session (Comet-style) | A technically, but legally risky | Unknown, likely no | L1 (litigation) |
| Rakuten Ichiba | Rakuten Affiliate link | D (B for logged-in Rakuten members) | Yes | L2 |
| Rakuten Ichiba | Bot or API ordering | Not allowed (bot orders prohibited) | n/a | L2 |
| Yahoo! Shopping | ValueCommerce link | D (B for logged-in LINE/Yahoo users) | Yes (inferred) | L1 (not researched) |
| AliExpress | Dropshipping API (ANYLINK as buyer) | A (ANYLINK is buyer or agent) | Unknown (Portals commission on API orders unverified) | L1 |
| AliExpress | Portals affiliate link | D/B | Yes | L1 |
| eBay | Buy/Order API via EPN partner | A, if partner approval is granted | EPN partner (likely, unverified) | L2 (access terms) |
| eBay | EPN link | D | Yes | L2 |
| Walmart | UCP / Gemini checkout | Not available in Japan (US only) | No confirmed attribution | L2 |
| Walmart | Link | D (Walmart.com does not ship to Japan; needs a forwarder) | Via Impact (unverified for forwarded orders) | L1 |
| Etsy | Link (Awin) | D | Yes (standard) | L1 (not researched) |
| iHerb | Link / referral code | D/B (ships to Japan) | Yes (codes) | Not researched |
| Shopify merchants | Agentic storefronts (Google/ChatGPT/Copilot) | Not available to JP buyers; Meta channel possibly includes JP (unverified) | Unknown (no attribution field confirmed) | L1 |
| Shopify merchants | Checkout Kit / Storefront API with merchant partnership | A/B (merchant opt-in) | Yes if Shopify Collabs or a direct deal (L3 needed) | L1 |
| Overseas brand sites (US) | Rye Universal Checkout | Not available (US shipping only) | No (not built) | L2 |
| JP to overseas proxy (Buyee and others) | Proxy purchase | B/C | Proxy's own program yes; store program unknown | L1 |
| Korean / Chinese / EU stores | Not researched | D presumed | Unknown | — |
| Digital subscriptions | Not researched | D presumed | Unknown | — |

### Inferences
- **Critical answer:** purchase, store-affiliate attribution and per-referrer payout coexist reliably today only at levels B/D (redirect with ANYLINK's tag plus an internal referrer ledger). Level A is achievable only where ANYLINK itself becomes buyer, agent or partner (AliExpress dropshipping, an eBay partner, Shopify merchant deals). There, revenue comes from margin or direct partner commission rather than store affiliate networks.

### Gaps
- L3 confirmations from Rye, Shopify, eBay EPN, AliExpress, Rakuten and Amazon Associates Japan are all outstanding.
- Korean, Chinese and EU stores, digital subscriptions, Coupang, Taobao, Bunjang, Firmly, Henry, Bolt and PayPal were not researched in this pass.
