# ANYLINK 競合・先行事例調査（Universal Commerce Layer）

調査日: 2026-12-12。調査範囲: Web検索約17回（英語・日本語）。出典URLはすべてインラインで記載。数値の多くは企業の自己申告か二次ソースで、その旨を明記した。検証できなかった項目は「未公開／未確認」とし、Gapsにまとめた。

凡例（ANYLINKの6機能との対応）: ①多サイト横断購入（各サイトでの会員登録不要） ②任意URLのアフィリエイト化 ③自動ストアフロント／シェルフ ④レビュー・記事の収益化 ⑤自社商品・デジタル商品の販売 ⑥日本の銀行口座へのJPY払い出し

---

## Q1. 機能を最も多く兼ね備えている企業はどこか（完全一致と部分一致の区別）

### Takeaway
今回確認できた範囲では、①〜⑥をすべて提供する企業は見つからなかった（完全一致はゼロ）。最も近いのは、②③④を備えるクリエイターコマース（ShopMy、LTK、楽天ROOM、Amazon Influencer）と、②をAPIで提供するB2Bインフラ（Skimlinks、Sovrn、Wildfire）。①はエージェント型チェックアウト（Rye、ChatGPT/ACP、Google UCP）が担う領域だが、OpenAIは2026年3月にInstant Checkoutを縮小しており、①を一般消費者向けに横断提供する事業はまだ定着していない。日本では、②〜④と⑥を満たすのは楽天ROOM（楽天市場限定）、Amazonアソシエイト／インフルエンサー（Amazon限定）、メルカリアンバサダー（メルカリ限定）など、いずれも自社EC限定の仕組みだけだった。

### Cited Findings

**ShopMy（米国・クリエイターコマース。②③④に一致、①⑤⑥は未確認）**
- 2025年10月22日、Avenir主導で7,000万ドルを調達し、評価額は15億ドル。Bain Capital Ventures、Bessemer、Menlo Venturesも参加。 — [PR Newswire/Morningstar](https://www.morningstar.com/news/pr-newswire/20251022ne03935/shopmy-raises-70m-at-15-billion-valuation-to-scale-the-curated-commerce-infrastructure-for-premium-brands-tastemakers-and-shoppers); [Latham & Watkins](https://www.lw.com/en/news/2025/10/latham-and-watkins-advises-shopmy-in-funding-round-at-valuation)
- 自社発表では、プラットフォーム経由の年間売上が10億ドル超、tastemaker（クリエイター）が18.5万人超、売上は前年比200%増、2024年から黒字。 — [PR Newswire/Morningstar](https://www.morningstar.com/news/pr-newswire/20251022ne03935/shopmy-raises-70m-at-15-billion-valuation-to-scale-the-curated-commerce-infrastructure-for-premium-brands-tastemakers-and-shoppers)
- 過去の調達: 2022年にシリーズA 800万ドル、2024年にシリーズB 7,750万ドル。 — [Tubefilter](https://www.tubefilter.com/2025/10/22/shopmy-funding-round-70-million-ecommerce-valuation/)
- Multiples.vcは累計調達1.75億ドル、売上8,000万ドル（売上倍率18.8倍）と推計。ラウンドの表記が報道と一致しないため、参考値扱い。 — [Multiples.vc](https://multiples.vc/private-comps/shopmy)
- 評価額は2025年中に約4.1億ドルから15億ドルへ上昇したとの記述あり。 — [Forbes 2025-11-03](https://www.forbes.com/sites/jamiegutfreund/2025/11/03/walmart-ltk-shopmy-and-the-trillion-dollar-shift-in-creator-commerce/)
- クリエイターへの報酬分配率と、日本在住クリエイターへの対応は確認できなかった（Gaps参照）。

**LTK（旧rewardStyle/LIKEtoKNOW.it、米国ダラス。②③④に一致）**
- 2021年11月にSoftBankから3億ドルを調達し、評価額は約20億ドル。これより新しい評価額は見つからなかった。 — [femfounded（二次）](https://femfounded.org/reference/ltk/); [Forbes](https://www.forbes.com/sites/jamiegutfreund/2025/11/03/walmart-ltk-shopmy-and-the-trillion-dollar-shift-in-creator-commerce/)
- 流通額は、年間40億ドル超・小売パートナー約7,000社とする記述と、「60億ドル超」とする記述（LTKの主張、Forbesは「60億ドル事業」と表現）がある。 — [everything-pr](https://everything-pr.com/ltk-the-retail-affiliate-infrastructure-of-the-creator-economy); [Forbes](https://www.forbes.com/sites/jamiegutfreund/2025/11/03/walmart-ltk-shopmy-and-the-trillion-dollar-shift-in-creator-commerce/)
- UKのクリエイターページでは、平均コミッション率10〜25%、平均月収1,200ポンドと説明。累計の支払額は30億ドル超（自社主張）。 — [creatorflow（二次）](https://creatorflow.so/blog/how-much-ltk-creators-make/); [femfounded](https://femfounded.org/reference/ltk/)

**楽天ROOM（楽天グループ・日本。②③④⑥に一致。ただし楽天市場の商品に限定）**
- 報酬は楽天アフィリエイトの通常料率で、ジャンル別に2〜4%（例: 食品4%、日用品3%、家電2%）。一部ショップは料率アップで最大20%。 — [TOKUMESHIブログ 2026-04](https://tokumeshi.hatenablog.jp/entry/2026/04/25/074910); [楽天ブログ 2026-04](https://plaza.rakuten.co.jp/rakutentokutoku/diary/202604050000/)
- ROOMのランクボーナスはS+3%、A+2%、B+1%。月の上限はS 50万円、A 10万円、B 1万円。 — [楽天ブログ](https://plaza.rakuten.co.jp/rakutentokutoku/diary/202604050000/); [r-zyunin](https://www.r-zyunin.com/rakuten-ichiba-guide/rakuten-ichiba-room)
- 通常報酬には上限がある（1商品1個あたり1,000円、同一購入者から月3,000円との記述）。自己購入は報酬の対象外。いずれも個人ブログの記述で、公式では未確認。 — [TOKUMESHI](https://tokumeshi.hatenablog.jp/entry/2026/04/25/074910)
- 2025年に料率が改定されたという情報は見つからなかった。経由購入時の追加ポイント倍率が廃止されたことに触れた動画は古い（約6年以上前）。 — [YouTube](https://www.youtube.com/watch?v=LRO42di76Vg)

**Amazon Influencer Program（②③④に一致。Amazon限定）**
- 2017年にAmazonアソシエイトの拡張として開始。Amazonのヘルプページでは提供国に日本が含まれるが、提供国の一覧はページによって食い違うとの指摘がある。 — [Sirency（二次）](https://www.sirency.com/blog/amazon-influencer-program); [hoo.be](https://hoo.be/blog/amazon-influencer-program)
- 2026年4月、Amazon JapanはAIインフルエンサー「MIRAI」による完全自律ライブコマースを実施した。インフルエンサープログラムそのものとは別の施策。 — [aww.tokyo](https://aww.tokyo/en/news/2026/04/1744/)

**メルカリアンバサダー（日本。②④に一致。メルカリ限定）**
- 報酬はアフィリエイトリンク経由の購入額の2%（1品あたり上限1,000ポイント）。キャンペーン期間中は5%。Web版のツールバーでリンクを生成する。報酬はポイント付与で、現金や口座振込ではない。 — [Value Added Resource](https://www.valueaddedresource.net/mercari-ambassador-affiliate-program/); [All About](https://news.allabout.co.jp/articles/o/71830/?page=2)

**バリューコマース LinkSwitch（日本ASP。②に一致：直リンクの自動変換）**
- サイトのヘッダーにJSタグを入れるだけで、直リンクを対応広告主のアフィリエイトリンクに自動変換する。対象は対応広告主に限られる。Yahoo!ショッピングはバリューコマースの独占で、他ASPでは扱えない。 — [MarkeZine](https://markezine.jp/article/detail/28185); [onamae.com](https://www.onamae.com/business/article/305908/)

**エージェント型・横断チェックアウト（①に相当）**
- Rye（2021年創業）: Universal Checkout APIは、商品URLとトークン化された決済手段を受け取り、加盟店サイトで注文を確定する。自社主張で15,000超の加盟店に対応。StripeのAgentic Commerce Suiteで承認エージェント。2022年10月にシード1,400万ドル（Dealroomは1,600万ドル・評価額6,400万ドル）。主導はa16z crypto。2025年にエージェントコマースへピボット。 — [Rye blog](https://rye.com/blog/stripe-agentic-commerce-suite-approved-agent); [Dealroom](https://dealroom.co/companies/rye/); [Agentic Commerce Index](https://agenticcommerceindex.com/entity/rye)
- ChatGPT Instant Checkout（OpenAI + Stripe、ACP）: 2025年9月にEtsyをローンチパートナーとして開始。2026年3月、OpenAIは単体機能としての優先度を下げ、「柔軟性が不足していた」と説明。実際に稼働したShopify店舗は約30にとどまったとの報道。現在はShopify加盟店も自社サイトで決済を完了する方式に戻っている。 — [Stripe newsroom](https://stripe.com/newsroom/news/stripe-openai-instant-checkout); [tacnode](https://tacnode.io/post/chatgpt-instant-checkout); [gigacommerce](https://gigacommerce.co/insights/ai-channels/chatgpt-instant-checkout-ended); [Digital Silk](https://www.digitalsilk.com/digital-trends/digital-trends-chatgpt-ecommerce/)
- Google Universal Commerce Protocol（UCP）: 2026年1月11日に公開。Shopify、Etsy、Wayfair、Target、Walmartと共同開発。 — [Opascope](https://opascope.com/insights/ai-shopping-assistant-guide-2026-agentic-commerce-protocols/); [revenueflows](https://revenueflows.ai/blog/chatgpt-instant-checkout)

**海外から日本ECで買う代理購入（①の日本版）**
- Buyee（日本の商品を海外ユーザーが購入する代理購入）: メルカリやヤフオクの手数料は1注文500円、一般ストアは約6%または500円。ZenMarketはメルカリで1品800円、推奨ストアで300円。保管期間はZenMarket 60日、Buyee 30日。 — [Torii Post](https://toriipost.com/guides/japan-proxy-shopping-services-compared/); [grabfromjapan](https://grabfromjapan.tokyo/buyee-vs-zenmarket-proxy-comparison/)
- いずれも海外ユーザー向けの越境サービスで、日本在住者が海外サイトで買う方向（ANYLINKの①）とは向きが逆。メルカリも2025年5月に越境販売を拡大している。 — [Mercari press 2025-05-07](https://about.mercari.com/en/press/news/articles/20250507_crossborder)

### Inferences
- 機能の対応表（筆者の整理。会社ごとの検証済み範囲は上記のとおり）:
  - 楽天ROOM: ②（楽天のみ）③④⑥。①⑤なし。
  - Amazon Influencer: ②（Amazonのみ）③④⑥（日本アソシエイト）。①⑤なし。
  - ShopMy / LTK: ②（多数の小売）③④。⑤（ShopMyは自社商品に一部対応との情報もあるが未確認）。⑥は未確認で、US中心。
  - Skimlinks / Sovrn / Wildfire: ②（API／自動変換）のみ。B2Bで、消費者向けの①③⑤⑥はない。
  - Rye / ACP / UCP: ①のみ（B2B API・プロトコル）。
  - ストアフロント型（Beacons、Stan Store、Linktree）: ⑤と簡易な③。②は個別の連携が必要。今回は検証できなかった。
- ANYLINKの独自性は、①〜⑥を一つのアカウントにまとめる点と、日本の主要EC（Amazon/楽天/Yahoo）にまたがるJPY払い出しにある。ただし各ECが自社アフィリエイトを抱え込んでいる構造（Yahoo!はバリューコマース独占、楽天は楽天アフィリエイト、Amazonはアソシエイト／もしも経由）が、日本での横断化の最大の障壁になると考えられる。

### Gaps
- ShopMyのクリエイター報酬分配率、日本在住者の参加可否、払い出し手段は見つからなかった。公式ヘルプの確認が必要。
- 次のプレイヤーは予算内で個別に検証できなかった: Honey以外の主要キャッシュバック（Rakuten Rewards/Ebates、TopCashback、Capital One Shopping、Karma）、Klarna、TikTok Shop / Shopee のアフィリエイト、Pinterest、Flip、Linktree、Beacons、Stan Store、Geniuslink、Lyst、ShopStyle Collective、Refersion、GoAffPro、Pinkoi、BUYMA、Tenso、LIPS、@cosme、MERY、noteのAmazon・楽天連携、Kauche、BASEアフィリエイト、Perplexity Shopping、Amazon Buy for Me、Henry Labs、Firmly.ai（Henry/Firmlyは検索結果ゼロ）。
- 楽天ROOMのユーザー数（MAU）、Amazon Influencerの日本開始日、もしもアフィリエイト「かんたんリンク」の詳細は未確認。
- 楽天ROOMの料率・上限は個人ブログからの引用で、公式ページでは未検証。

---

## Q2. 失敗・撤退・ピボットした先行事例とその理由

### Takeaway
確認できた失敗の型は4つ。(a) 売上に見合わない高バーン率（Fast）、(b) 社内の推進者の離脱と露出不足（Amazon Spark）、(c) 買収後の閉鎖（Polyvore）、(d) アフィリエイト帰属（attribution）の横取りへの反発と規制強化（Honey）。さらにChatGPT Instant Checkoutの縮小（2026年3月）は、横断チェックアウトに加盟店の協力が集まらない難しさを示す最新の例である。

### Cited Findings
- **Fast（ワンクリック決済、2019年創業、2022年4月に閉鎖）**: 調達額は約1.2億〜1.245億ドル（2020年3月にStripe主導のシリーズA 2,000万ドル、2020年11月にシリーズB 1.02億ドル）。2021年の売上は約60万ドル、バーン率は最大で月1,000万ドル（The Information経由の報道）。成長が遅くバーン率が高いため、追加調達ができなかった。 — [TechCrunch 2022-04-05](https://techcrunch.com/2022/04/05/fast-shuts-doors-after-slow-growth-high-burn-precluded-fundraising-options/); [NPR](https://www.npr.org/2022/04/05/1091077398/checkout-startup-fast-is-shutting-down-after-burning-through-investors-money); [Fintech Futures](https://www.fintechfutures.com/fintech/stripe-backed-one-click-checkout-fintech-fast-folds)
- **Amazon Spark（2017年開始、2019年6月終了）**: Prime会員向けの買えるフォトフィード（Instagram型）。推進者だったVPのChee Chewが2019年初めに退社した後に終了し、#FoundItOnAmazonに置き換えられた。アプリ内で目立たない配置だったこと、Prime会員限定だったことが不振の原因として挙げられている（分析記事の見解）。 — [TechCrunch 2019-06-14](https://techcrunch.com/2019/06/14/amazon-spark-the-retailers-two-year-old-instagram-competitor-has-shut-down/); [FashionUnited](https://fashionunited.com/news/retail/amazon-replaces-social-discovery-app-amazon-spark-with-founditonamazon/2019062128460); [Failory](https://www.failory.com/amazon/spark)
- **Polyvore（2018年4月に閉鎖）**: SSENSEが資産を買収した直後に閉鎖し、トラフィックをSSENSEへ転送した。前の所有者（Verizon/Yahoo）の下で収益が落ちていたとの見方もあるが、推測にとどまる。 — [Racked](https://www.racked.com/2018/4/6/17207450/polyvore-ssense-shutdown-mood-boards-collage); [Marketing Dive](https://www.marketingdive.com/news/polyvore-shuts-down-following-acquisition-by-ssense/520861/); [Wikipedia](https://en.wikipedia.org/wiki/Polyvore)
- **Honey（PayPalが約40億ドルで買収）**: 2024年12月、MegaLagの調査動画が、クリエイターのアフィリエイトCookieを上書きしてコミッションを横取りしていると指摘した。LegalEagleやWendoverなどが集団訴訟を起こし、ユーザーが700万人超、提携店舗が7,000減少したとの報道がある。GoogleはChromeウェブストアのポリシーを改定し、拡張機能が「ユーザーへの直接的かつ透明な利益」を伴う場合にのみアフィリエイトリンクを認めることにした（2025年3月）。2025年11月21日、連邦裁判所は原告が認識可能な損害を示していないとして訴えを棄却。控訴の有無は未確認。 — [TechCrunch 2025-01-05](https://techcrunch.com/2025/01/05/youtuber-legaleagle-sues-paypal-over-sleeping-leech-honey-extension); [Android Authority](https://www.androidauthority.com/chrome-honey-policies-3534359/); [Bloomberg Law](https://news.bloomberglaw.com/litigation/paypals-honey-sheds-influencers-affiliate-link-hijacking-suit); [Dexerto](https://www.dexerto.com/youtube/honey-loses-over-7-million-users-and-7000-stores-following-youtubers-viral-expose-3397619/)
- **ChatGPT Instant Checkout（2025年9月開始、2026年3月に縮小）**: 約100万店舗が対象とされたが、実際に稼働したShopify店舗は約30。Shopifyの4%手数料が報じられたが、OpenAIは公表しなかった。 — [gigacommerce](https://gigacommerce.co/insights/ai-channels/chatgpt-instant-checkout-ended); [tacnode](https://tacnode.io/post/chatgpt-instant-checkout)
- **Rye**: Web3向けの事業から2025年にエージェントコマースへピボット。 — [Agentic Commerce Index](https://agenticcommerceindex.com/entity/rye)

### Inferences
- ANYLINKへの示唆:
  - Fastの例から、決済・チェックアウトを自前で作る事業は固定費が重い。初期はAPI（Rye型）や既存ASPに乗るのが妥当と考えられる。
  - Honeyの例から、帰属（ラストクリック）を奪う設計は小売・クリエイター・プラットフォーム（Chrome）の三方から反発を受ける。ブラウザ拡張でのリンク上書きは避けるべき。
  - ChatGPTの例から、大手でも①（横断購入）への加盟店の協力を得るのは難しい。①は後回しにし、②③④⑥を先行させる順序が現実的と推察される。

### Gaps
- Bolt（人員削減・評価額の下落）、Shopkick、Wanelo、Fancy、Keep.com、Wish、KlarnaによるAPRIL・Laybuy関連、ShopStyle Collectiveの再編、Linkbyについては、予算内で検索できなかった。

---

## Q3. 主要プレイヤーの基本データ（未公開は「未公開」）

### Takeaway
ShopMy（評価額15億ドル、2025年10月）とLTK（約20億ドル、2021年）が評価額の上位2社。B2BのWildfire（2017年創業、加盟店約5.8万）とSkimlinks（出版社への分配約75%は二次情報）は、ANYLINKの裏側の候補になる。売上・MAU・日本の銀行口座への払い出し対応は、ほとんどの社で未公開または未確認だった。

### Cited Findings
| 企業 | 創業 | 本社 | 規模 | 調達/評価額 | 収益モデル・分配 | 日本対応 | 出典 |
|---|---|---|---|---|---|---|---|
| ShopMy | 未確認 | 米国 | 流通10億ドル超/年、18.5万クリエイター | 累計約1.55億ドル超、評価額15億ドル（2025-10） | ブランド側のコミッションとSaaS。分配率は未公開 | 未確認 | [PRN](https://www.morningstar.com/news/pr-newswire/20251022ne03935/shopmy-raises-70m-at-15-billion-valuation-to-scale-the-curated-commerce-infrastructure-for-premium-brands-tastemakers-and-shoppers) |
| LTK | 2011（未検証） | 米国 | 流通40〜60億ドル超 | 3億ドル（SoftBank）、評価額約20億ドル（2021） | コミッション率10〜25%（UK） | 未確認 | [Forbes](https://www.forbes.com/sites/jamiegutfreund/2025/11/03/walmart-ltk-shopmy-and-the-trillion-dollar-shift-in-creator-commerce/) |
| Wildfire Systems | 2017 | 米国サンディエゴ | 加盟店約5.8万 | 1,500万ドル（2021） | ホワイトラベルのキャッシュバック、API（merchant/coupon/transaction） | 未確認 | [MediaPost](https://www.mediapost.com/publications/article/365776/wildfire-which-powers-microsoft-cashback-raises.html); [Wildfire](https://www.wildfire-corp.com/custom-cashback-loyalty-rewards) |
| Skimlinks（Taboola） | 未確認 | 英国 | 未公開 | 未公開 | 出版社への分配約75%（二次。公式ページでは未確認） | 東京オフィスとの記述あり（二次） | [makeinfluence](https://www.makeinfluence.com/en/academy/skimlinks-viglink-sovrn-commerce-and-automatic-affiliate-link-conversion); [Grokipedia](https://grokipedia.com/page/Skimlinks) |
| Sovrn Commerce（旧VigLink） | 未確認 | 米国 | 未公開 | 未公開 | 分配率は未公開（約25%を保持との説あり） | 未確認 | [seoaffiliatedomination](https://www.seoaffiliatedomination.com/blog/sovrn) |
| Rye | 2021 | 米国 | 加盟店1.5万超（自社） | シード1,400〜1,600万ドル（2022） | チェックアウトAPI | 未確認 | [Dealroom](https://dealroom.co/companies/rye/) |
| 楽天ROOM | 未確認 | 日本 | MAU未公開 | 楽天グループ | 料率2〜4%＋ランクボーナス最大3% | 対応（楽天キャッシュ／ポイント） | [楽天ブログ](https://plaza.rakuten.co.jp/rakutentokutoku/diary/202604050000/) |
| メルカリアンバサダー | 未確認 | 日本 | 未公開 | メルカリ | 2%（上限1,000pt）、ポイント付与 | 対応（ポイント） | [VAR](https://www.valueaddedresource.net/mercari-ambassador-affiliate-program/) |
| Fast（閉鎖） | 2019 | 米国 | 2021年の売上約60万ドル | 約1.245億ドル | 決済手数料 | — | [TechCrunch](https://techcrunch.com/2022/04/05/fast-shuts-doors-after-slow-growth-high-burn-precluded-fundraising-options/) |

- 払い出しの基盤: PayPal PayoutsはJPを「Fully localized」としている。海外のクリエイタープラットフォームがPayPal経由で日本在住者へ払い出す技術的な経路はある。 — [PayPal Developer](https://developer.paypal.com/payouts/supported-features)
- Wildfireは、ChatGPTやClaudeなどAIの提案を経由した購入にもキャッシュバックを付与する機能を発表。 — [PR Newswire](https://www.prnewswire.com/news-releases/wildfire-loyalty-platform-first-to-enable-users-to-earn-cashback-and-rewards-on-ai-assisted-shopping-302490408.html)

### Inferences
- ANYLINKの「運営者が20%、ユーザーへ80%」という配分は、Skimlinksの約75%（二次情報）と近い水準。ただし、Skimlinks等を経由すると取り分が二重に差し引かれる（例: 100のうちSkimlinksが25を取り、残り75の80%がユーザーで60、ANYLINKは15）。ANYLINKの実質的な取り分は小さくなる見込み。

### Gaps
- MAU、売上、日本の銀行口座への払い出し対応の可否は、ほぼすべての社で一次情報を確認できなかった。

---

## Q4. 提携・OEM・API・ホワイトラベルで初日からほぼ全機能を揃えられるか。日本で使えるのはどこか

### Takeaway
確認できた範囲では、1社で全機能を賄えるプロバイダーはない。現実的な組み合わせは、②にWildfire/Skimlinks/Sovrnのリンク変換API（海外EC向け）と、日本ASP（バリューコマースのLinkSwitch、もしも、楽天アフィリエイト、Amazonアソシエイト）を組み、①にRye（米国の加盟店中心）を使う形。いずれのB2Bプロバイダーも、日本の加盟店網や日本在住ユーザーへの対応は確認できなかった。日本のEC（Amazon.co.jp/楽天/Yahoo）は各社の規約上、ANYLINKが一括で受け取り再分配するモデルが認められるか不明で、これが最大のリスクになる。

### Cited Findings
- Wildfireは、ホワイトラベルのキャッシュバック用ブラウザ拡張と、merchant/coupon/transaction APIを企業向けに提供している（Microsoft Cashbackの基盤）。 — [Wildfire](https://www.wildfire-corp.com/cashback-white-label-browser-extensions); [Wildfire API](https://www.wildfire-corp.com/custom-cashback-loyalty-rewards); [MediaPost](https://www.mediapost.com/publications/article/365776/wildfire-which-powers-microsoft-cashback-raises.html)
- SkimlinksはReporting APIとMerchant APIを提供（二次情報）。SovrnはAPIがないとの指摘もある（単一のレビュー記事、未確認）。 — [getchatads](https://www.getchatads.com/blog/five-best-affiliate-networks-for-ai-shopping-assistants/); [Skimlinks vs Sovrn比較](https://sourceforge.net/software/compare/Skimlinks-vs-Sovrn/)
- RyeのUniversal Checkout APIは、URLと決済トークンから代理で注文できる（①の候補）。 — [Rye blog](https://rye.com/blog/skyfire-agentic-commerce-stack); [Rye x AgentCash](https://rye.com/blog/agentcash-x402-agentic-commerce)
- バリューコマースのLinkSwitchは、日本の対応広告主の直リンクを自動変換できる。Yahoo!ショッピングはバリューコマース独占。 — [MarkeZine](https://markezine.jp/article/detail/28185); [onamae.com](https://www.onamae.com/business/article/305908/)
- バリューコマースはドイツのYieldkitとアフィリエイト事業で提携している（海外加盟店への接続経路の可能性）。 — [voix.jp](https://voix.jp/biz/?p=62962)
- ShopifyはChatGPT向けのエージェント型チェックアウトを提供しており、追加手数料なし（標準の決済手数料のみ）としている。 — [gigacommerce](https://gigacommerce.co/insights/ai-channels/chatgpt-instant-checkout-ended)

### Inferences
- 初日の構成案（推論）:
  - ②の日本分はバリューコマースLinkSwitch、もしも、楽天、Amazonアソシエイト。②の海外分はSkimlinksまたはWildfire。
  - ③④は自社開発（商品データはAPIで取得）。
  - ⑤はStripe/Shopify/BASE等と連携。
  - ⑥は自社が国内で受け取り、ユーザーへ振込。資金移動業や前払式支払手段など法規制の確認が必要（別担当の領域）。
  - ①は当面、Ryeの米国加盟店に限定するか見送る。
- Amazonアソシエイト（日本）や楽天アフィリエイトの規約が、第三者が一括で受け取って再分配する形を認めているかは未確認。ROOMやAmazon Influencerと直接競合し、アカウント停止を受けるリスクがある（推論。要規約確認）。

### Gaps
- Skimlinks、Sovrn、Wildfire、Ryeが日本の加盟店（楽天・Yahoo・Amazon.co.jp）に対応しているか、日本法人の顧客を受け入れているかは確認できなかった。各社への直接問い合わせが必要。
- ShopMy APIの存在、ShopMyの「Universal Cart」と呼ばれる機能の有無は検証できなかった。
- Henry Labs、Firmly.ai、Perplexity Shopping、Amazon「Buy for Me」の詳細は未調査。
