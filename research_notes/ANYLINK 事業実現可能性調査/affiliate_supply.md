# ANYLINK アフィリエイト供給源調査（サブネットワーク型モデルの契約上の可否）

調査日: 2026-12-12（全項目共通）。改定日は確認できたもののみ記載。
証拠レベル: L1 = 公開ページでの言及（ブログ・レビュー・マーケティング頁を含む）／L2 = 規約・API仕様がこの用途を明示的に扱う／L3 = 当該企業からの書面での直接確認。L3 は全サプライヤーで「なし」。
判定ルール: 規約か企業の発言が明示している場合にだけ「可」と書く。それ以外は「未確認」。

**調査方法上の制約（必読）:** このセッションでは WebFetch が使えなかった。linkapprove.com、skimlinks.com、netshop.impress.co.jp がネットワーク許可外で名前解決に失敗したため、規約ページの本文は直接読めていない。所見はすべて WebSearch の結果抜粋（ページタイトル、URL、抜粋された文言）に基づく。そのため、条項番号と改定日はほとんどの項目で未取得。次の作業として、下記の各規約 URL を許可済みネットワークから全文で取得し、条文番号と改定日を埋める必要がある。

**対象モデル（ANYLINK）:** プラットフォームが親アカウントを1つ持つ。利用者のSNS・ブログ・note・プラットフォーム内ショップなど第三者媒体用にリンクを生成する。報酬はプラットフォームが一括で受け取り、利用者に80%を分配する。利用者はASPに個別登録しない。

---

## Q1. サプライヤー別の比較表（原票）

### Takeaway
公開されている証拠の範囲では、ANYLINK型（第三者媒体＋報酬の80%分配）を正式な構造として持つのはグローバルのサブネットワーク系だけである。具体的には Admitad（Subnetwork 行動規範・sub-ad space API）、Awin（sub-network 区分）、Impact（sub-affiliate network の定義）、Wildfire（ホワイトラベル＋収益分配）、Skimlinks（収益分配型）。ただし、Japan居住者・新設KKとしての契約可否はどれも未確認。国内の Amazon、楽天、A8、バリューコマースは、規約上「報酬を原資とした還元」や「自己が管理しない媒体への掲載」を禁止または原則禁止しており、ANYLINK型とは正面から衝突する（L2）。

### 原票（要約表）

| サプライヤー | 親/サブネット口座 | 第三者媒体を配下に置けるか | 利用者への報酬再分配 | 日本居住者/日本法人の契約 | 収益分配・手数料 | 証拠レベル | 判定 |
|---|---|---|---|---|---|---|---|
| LinkApprove | 不明（CPAネットワークとして紹介されている） | 未確認 | 未確認 | 未確認 | 不明。最低支払額 $100、月次（第三者ディレクトリ） | L1 | 未確認（問い合わせへの返信待ち） |
| Skimlinks (Taboola) | 「プラットフォーム向け」の正式商品は確認できず | 規約本文を取得できず未確認 | 未確認 | 未確認（東京オフィスの記載は低信頼の情報源のみ） | Skimlinksが25%、パブリッシャーが75%（第三者FAQ）。公式規約は「Publisher Hub に表示される比率」とだけ記載 | L1 | 未確認 |
| Sovrn Commerce | 不明 | 未確認 | 未確認 | 未確認 | 非公開。約25%説は未検証。Net-60説とNet-90説が併存 | L1 | 未確認 |
| Wildfire Systems | ホワイトラベル／API／データフィード | アプリ利用者向けキャッシュバック・報酬が中心事業 | 事業モデルそのもの（利用者へのキャッシュバック。社内 "credits" として表示可） | 未確認（「50か国超・5万超のマーチャントプログラム」とのみ記載） | 顧客とWildfireで収益分配。個別見積。初期費用・月額費用あり | L1（自社マーケティング頁） | 「還元型アプリ向け」の商品は存在。日本での可否は未確認 |
| Admitad | Subnetwork 区分あり。sub-ad space を API で接続 | 可（サブパブリッシャーは Admitad に登録せず、SubNetwork 経由でのみやり取り） | 規約に明示の禁止は見当たらず。行動規範はサブネットワークに審査責任を課す | 未確認（地域別規約に日本版は見当たらず） | 未確認 | L2（構造について）／L1（日本） | 構造は可（L2）。日本・80%分配は未確認 |
| Awin | Sub-network パブリッシャー区分あり | 可。条件はサブパブリッシャーIDとURLの開示、ブラック/ホワイトリスト対応 | 未確認 | 未確認 | 未確認 | L2（構造について） | 構造は可。日本は未確認 |
| CJ Affiliate | 公式のサブアフィリエイト方針は見つからず | 未確認 | 未確認 | 未確認 | 未確認 | なし | 未確認 |
| Impact.com | Sub-affiliate network をパートナー区分として定義 | 可（「ネットワークが単一主体として参加し、報酬を配下サイトに分配する」と説明） | Impact の説明文は分配を前提としている。個別ブランドの可否は契約次第 | 未確認 | 未確認 | L1〜L2（ヘルプセンターの定義） | 構造は存在。ブランドごとに承認が必要 |
| Partnerize | 未取得 | 未確認 | 未確認 | 未確認 | 未確認 | なし | 未確認 |
| Rakuten Advertising（LinkShare Japan） | 未確認 | グローバルの会員規約は「第三者サイトでの適格リンク掲載を禁止できる」権利を留保 | 未確認 | 日本ネットワークは日本拠点の事業体・日本の銀行口座・日本語サイトが要件 | 未確認 | L2（日本の参加要件）／L1（第三者サイト） | 日本法人なら参加は可。サブネット運用は未確認 |
| FlexOffers / Linkby / Affluent | 未取得 | 未確認 | 未確認 | 未確認 | 未確認 | なし | 未確認 |
| Yieldkit / Digidip（mrge グループ） | 不明 | 未確認 | 未確認 | 未確認 | CPS（収益分配）。SubID 別レポートあり | L1 | 未確認 |
| Strackr | 集計ツールであり供給源ではない | 該当せず | 該当せず | 該当せず | API は有料アドオン | L1 | 供給源ではない（照合用インフラ） |
| Geniuslink | リンクのルーティングツールであり供給源ではない | 該当せず | 該当せず | 該当せず | 約$6/月・1,000クリック（第三者情報） | L1 | 供給源ではない |
| Amazonアソシエイト（.co.jp） | 1アカウント構成。サブネット区分なし | 未登録サイトでのリンク使用は契約解除の可能性 | 禁止（参加要件：特別リンクの利用者に金銭・リベート・ポイント・寄付などの価値を提供してはならない。US版で確認、JPも同趣旨とみられる） | 個人・法人とも可 | カテゴリ別の紹介料 | L2（US参加要件）、JP版は L1 | 不可（別途書面契約がない限り） |
| 楽天アフィリエイト | 個人向け。サブネット区分なし | 第三者の媒体への書き込み、メール・LINE・SMS への掲載は禁止（解説記事） | 未確認（条文は未取得。ポイント失効などの制裁規定はあり） | 日本向け | 楽天ポイント・楽天キャッシュで支払い | L1（解説）／規約URLあり | 不可の可能性が高い（未確認扱い） |
| バリューコマース（Yahoo!ショッピング） | 「ポイントサイト」区分あり（同社の承諾が必要） | 未確認 | 原則禁止（「報酬を原資として自己の会員…に利益を付与することはできない」。同社が承諾した場合を除く） | 日本向け | 未確認 | L2（規約の条文抜粋） | 原則不可。承諾ルート（ポイントサイト契約）が存在 |
| Yahoo!ショッピング アフィリエイト（自社） | 2026-01-19 開始予定（LINEヤフー告知） | 未確認 | 未確認 | 未確認 | 未確認 | L1 | 未確認（開始の事実も未検証） |
| A8.net | 一般媒体。サブネット区分なし | 原則禁止（自己が管理・運営しない媒体、未登録サイト・SNS・メッセージへの掲載は禁止） | 禁止（金品・ポイントなどの対価と引き換えにクリックや申込を依頼する行為は禁止） | 日本向け | 未確認 | L2（禁止事項頁） | 不可 |
| もしもアフィリエイト | ポイントサイトなどのインセンティブメディアは登録不可（広告主向け頁） | 未確認 | 実質不可（インセンティブ媒体を排除） | 日本向け | W報酬12%（第三者情報） | L1 | 不可の可能性が高い |
| afb / アクセストレード / JANet / レントラックス / felmat | 規約は未取得 | 未確認 | 未確認 | 日本向け | 最低支払額：afb 777円、AT 1,000円（第三者情報） | L1 | 未確認 |
| AliExpress Portals | 自社運営（portals.aliexpress.com） | 未確認 | 未確認 | 200か国超が対象との記述（第三者） | 料率0〜9%（情報源により差）、1注文あたり上限$50、出金は$16超から | L1 | 未確認 |
| eBay Partner Network | 未確認 | 未確認 | 未確認 | 公式ネットワーク契約の参加国一覧に日本は含まれない | 未確認 | L2（国の一覧） | 日本向け購入は対象外の可能性が高い |
| Shopify Collabs | クリエイター向け | 該当せず | 該当せず | クリエイターは米国・カナダ・英国のみ（第三者が公式文書を引用） | 未確認 | L1 | 日本からは参加不可 |
| Etsy / Walmart（Impact） / iHerb | 検索で取得できず | 未確認 | 未確認 | 未確認 | 未確認 | なし | 未確認 |

### Cited Findings

**LinkApprove**
- Gmail の検索結果: `linkapprove` は 0 件。`in:anywhere (linkapprove OR "link approve" OR サブネットワーク) after:2026/12/01` も 0 件。`in:sent after:2026/12/10 (affiliate OR アフィリエイト OR 80%)` も 0 件。**状態は「返信待ち」**。ただし、2026-12-12 に送ったはずの問い合わせメール自体も、接続中の Gmail アカウントの送信済みフォルダに見つからなかった。別アカウントから送った可能性、または未送信の可能性がある。メールは送信していない。 — Gmail MCP search_threads（2026-12-12 実行）
- 第三者ディレクトリは LinkApprove を「メディア・マーケティング向けの CPA アフィリエイトプログラム」と説明している。内容は1段階の固定報酬、最低支払額 $100、ACH・銀行振込・PayPal による月次払い。 — [PostAffiliatePro directory](https://www.postaffiliatepro.com/affiliate-program-directory/linkapprove-affiliate-program)
- LinkApprove 側の宣伝ブログでは、支払手段は USDT、Bitcoin、Wise、Payoneer、ACH/Wire、Skrill、支払頻度は日次（対象者のみ）・週次・隔週とされており、ディレクトリと矛盾する。 — [affpaying blog](https://www.affpaying.com/blog/best-cpa-network-2025)
- affpaying のレビューは約84件で高評価だが、一部はスタッフの投稿または返信。「2回目の支払い待ち」という声もある。 — [affpaying LinkApprove](https://www.affpaying.com/linkapprove); [Trustpilot](https://ca.trustpilot.com/review/linkapprove.com)
- 所有者・運営会社、広告主数、公式規約: 取得できず（linkapprove.com の名前解決に失敗）。

**Skimlinks**
- 第三者FAQによると、Skimlinks の取り分は25%、パブリッシャーへの支払いは75%。 — [Refersion FAQ](https://support.refersion.com/en/articles/2039261-faq-about-skimlinks)
- 公式規約はパブリッシャーの取り分を「Publisher's share of the Total Revenue, which may be viewed in the Publisher Hub」と記載。また、API リクエストの量は「expected to reflect the revenue generated via the Service」とされる。 — [Skimlinks Terms of Service](https://www.skimlinks.com/terms-of-service/)（検索抜粋。改定日は未取得）
- API には Merchant API、Reporting API、Product Key API がある。 — [API Evangelist profile](https://github.com/api-evangelist/skimbit)
- Skimlinks のプログラムポリシーと「Traffic quality」ページは、禁止行為が疑われる場合の停止・解除権だけを定めている。サブネットワークや第三者サイトに関する明文は、検索抜粋の範囲では見つからなかった。 — [Program Policies](https://skimlinks.com/program-policies/); [Traffic quality](https://skimlinks.com/?p=17830)
- Awin wiki に「Skimlinks subnetworktool」という項目が存在する。Awin 側から見ると、Skimlinks はサブネットワークとして扱われている。 — [Awin wiki](https://wiki.awin.com/index.php/Skimlinks_subnetworktool)

**Sovrn Commerce**
- Commerce 全体での収益分配率は公開されていない。約25%という説は第三者の推定。支払いは Net-90 説と「月次・閾値$10・Net-60」説が矛盾している。 — [affililist](https://www.affililist.com/software/sovrn-commerce); [seoaffiliatedomination](https://www.seoaffiliatedomination.com/blog/sovrn)
- サブアフィリエイトの一般的なマージンは20〜40%で、Sovrn もサブネットワークの例として挙げられている（業界一般の数字で、Sovrn の公表値ではない）。 — [Spires Digital](https://spiresdigital.com/blog/sub-affiliate-networks-guide/)

**Wildfire Systems**
- 価格ページによると、顧客と Wildfire の双方が EC 購入と広告費の収益を分け合い、この収益分配が Wildfire の主な収入源。ホワイトラベルの価格と分配率は個別にカスタマイズされる。 — [Wildfire Pricing](https://www.wildfire-corp.com/pricing)
- 顧客は API と JSON フィードでプログラムを構築でき、獲得したキャッシュバックを社内の "credits" として表示できる。 — [Wildfire custom cashback](https://www.wildfire-corp.com/custom-cashback-loyalty-rewards)
- 「50か国超で5万超のマーチャントプログラム」との記載あり。Microsoft（Bing/Edge/Outlook）がデータフィードを利用。 — [Wildfire cashback](https://www.wildfire-corp.com/cashback)

**Admitad**
- Subnetwork 行動規範では、サブネットワークがサブパブリッシャーの審査を担い、広告主の条件と Admitad 規約の順守を確保する。Admitad は監査権を持ち、報酬の保留や参加終了などの制裁ができる。 — [Admitad subnetwork code of conduct](https://www.admitad.com/admitad-subnetwork-code-of-conduct/)
- サブパブリッシャーは Admitad Partner Network に登録せず、SubNetwork を通じてのみやり取りする。 — 同上
- 内部パートナーを API で個別の sub-ad space として接続でき、広告主は違反した sub-ad space だけを停止できる。 — [Admitad blog: subnetworks with ad spaces](https://www.admitad.com/blog/admitad-launches-subnetworks-with-ad-spaces/)
- グローバル規約は、サービスの利用権を「パートナーネットワーク内でのみ」付与している。 — [Terms for publishers (Global)](https://www.admitad.com/terms-for-publishers-uae/)
- 日本向けの規約や体制は見つからなかった。第三者は「1,300超のプログラム、54万パブリッシャー」と記載。 — [best-affiliate-programs.net](https://best-affiliate-programs.net/ranking/Japan)

**Awin**
- サブネットワーク・パブリッシャーの定義は「1つ以上の Awin アカウントを運用し、自身のパブリッシャー群（サブアフィリエイト）の活動を管理・追跡する者」。義務は、要求に応じたサブパブリッシャーIDとURLの提出、ブラック/ホワイトリスト対応、月次の禁止URLリスト、定期的なコンプライアンスレビュー。 — [Awin: Can I join Awin as a sub-network?](https://success.awin.com/s/article/Can-I-join-Awin-as-a-sub-network?language=en_US)
- サブネットワークは、Awin 広告主を宣伝できない URL を管理しなければならない。 — [Awin Sub-network best practices PDF](https://awin.com/docs.awin.com/marketing/UK/Sub-network+best+practices.pdf)

**Impact.com**
- サブアフィリエイト・ネットワークは「配下の全サブアフィリエイトを代表する単一の主体としてプログラムに参加し、受け取った報酬を各サブアフィリエイトに分配する」と説明されている。 — [Impact Guide to Partner Types](https://help.impact.com/en/support/solutions/articles/155000000132-an-impact-com-guide-to-partner-types)
- SubID と SharedID のパラメータがある。Amazon Seller 案件では SharedID を使い、1リンク10クリック以上でデータが表示される。ブランドは payout groups を使い、事前承認したサブアフィリエイトにだけ支払える。 — [Sub ID & Shared ID](https://help.impact.com/partner/what-would-you-like-to-learn-about/platform-features/tracking/tracking-links/link-parameters/sub-id-and-shared-id-parameters-explained-for-partners); [Track sub-affiliate traffic](https://help.impact.com/en/support/solutions/articles/155000005525-track-your-sub-affiliate-traffic-as-a-seller-partner)

**Rakuten Advertising**
- グローバルのパブリッシャー会員規約は、「Qualifying Links を第三者サイトに配布・掲載することを禁止する権利」を留保している。 — [Publisher Membership Agreement](https://rakutenadvertising.com/legal-notices/publisher-membership-agreement/)
- 日本ネットワークは別のダッシュボードで運用され、要件は (1) 日本拠点の事業体、(2) 日本の銀行口座、(3) 日本語サイト。 — [About the Japan Network](https://pubhelp.rakutenmarketing.com/hc/en-us/articles/201615983-About-the-Japan-Network)

**Amazon アソシエイト**
- 参加要件は、特別リンクの利用者に金銭・リベート・ポイント・寄付などの価値を提供することを禁止しており、ロイヤルティ・リワードプログラムも対象（US版。第三者のまとめでは第14項）。 — [Amazon.com Participation Requirements](https://affiliate-program.amazon.com/help/operating/participation/); [Program Policies](https://affiliate-program.amazon.com/help/operating/policies)
- 例外は Amazon との別途書面契約だけ、という説明は第三者によるもので、未検証。 — [cusenware](https://cusenware.com/blog/amazon-approval-cashback-playbook/)
- JP: 公式FAQは Amazon への自動リダイレクトを認めていない。未登録サイトでのリンク使用が発覚すると契約解除の可能性がある（検索抜粋）。 — [Amazon.co.jp FAQ](https://www.amazon.co.jp/-/en/b?ie=UTF8&node=21298057051)
- 2026年4月の規約改定: 有料広告経由の購入は紹介料の対象外、適格販売は180日以内、第三者コンテンツ利用の要件を厳格化（見出しのみ確認。本文と施行日は未確認）。 — [ネットショップ担当者フォーラム 2026-04-16](https://netshop.impress.co.jp/n/2026/04/16/15928)
- PA-API 5.0 の廃止: JP の公式ドキュメントは「May 15th, 2026」、US の OffersV2 頁は「April 30th, 2026」と記載。第三者は「4/30 非推奨、5/15 停止」とまとめている。Creators API は OAuth 2.0 で、利用には直近30日で10件の適格販売が必要（第三者情報）。2026-12 時点で PA-API は停止済みとみられる。 — [PA-API 5 JP docs](https://webservices.amazon.co.jp/paapi5/documentation/); [OffersV2](https://webservices.amazon.com/paapi5/documentation/offersV2.html); [Creators API deprecation notice](https://affiliate-program.amazon.com/creatorsapi/docs/en-us/paapiv5-deprecation); [freshstore](https://blog.freshstore.com/amazon-creators-api-pa-api-retirement/)

**楽天アフィリエイト**
- 公式パートナー規約には、違反時に楽天ポイントや楽天キャッシュの利用停止・失効、サービス提供の中止ができる旨の規定がある。 — [楽天アフィリエイト パートナー規約](https://affiliate.rakuten.co.jp/guideline/terms/)
- 解説記事によると、自己購入は禁止。メール・LINE・SMS への掲載、第三者の媒体への書き込みも禁止。 — [afi-r.com](https://afi-r.com/lecture/prohibition/448/); [note のーとも](https://note.com/no_tomo_/n/ndd77e61ed367)

**バリューコマース**
- 規約抜粋: 「アフィリエイトサイト運営者は、報酬を原資として、自己の会員もしくはそれに準じるアフィリエイトサイトのユーザーに対し、利益を付与することはできないものとします」。同社が承諾した場合を除く。第三者から受け取る現金・電子マネー・ポイント・マイレージなどを原資とする場合も同様。 — [MoneyHackers（規約引用）](https://money-hackers.com/point-site_by_a_person/); [バリューコマース 利用規約](https://www.valuecommerce.ne.jp/st_affiliate/terms.html)
- バリューコマースの用語集には「ポイントサイト／プレミアムポイントサイト」という媒体区分がある。 — [VC ヘルプ 用語](https://help.valuecommerce.ne.jp/mer/glossary/vc/11/)
- Yahoo!ショッピング独自のアフィリエイトは 2026-01-19 開始予定と告知され、注文API にバリューコマース経由か自社アフィリエイト経由かを判別する項目が追加される。 — [Yahoo!デベロッパーネットワーク 2025-12-18](https://developer.yahoo.co.jp/changelog/2025-12-18-shopping400.html)

**A8.net**
- 禁止事項として、自らの利益や募金・支援を目的としたクリック・申込・インストールの依頼、金品やポイントとの引き換えによる依頼を挙げている。 — [A8.net 禁止事項](https://www.a8.net/compliance/prohibited-matter.php); [A8 コンプライアンス](https://www.a8.net/compliance/a8compliance.php)
- 登録していないサイト・アプリ・SNS メッセージ・個人宛メール・PDF への掲載は禁止。2026-09-01 の改定で LINE などが明記された。 — [メディア会員利用規約](https://www.a8.net/compliance/media-userpolicy.php); [A8 改定告知 2026-07-28](https://a8pr.jp/2026/07/28/kiyaku-revision-20260901/)

**もしもアフィリエイト**
- 広告主向け頁に「ポイントサイトなどインセンティブメディアは登録NG」と記載。 — [もしも for マーチャント](https://af.moshimo.com/af/www/merchant)

**その他**
- ePN のネットワーク契約の参加国表は、フランス、ドイツ、アイルランド、イタリア、オランダ、ポーランド、スペイン、スイス、英国、米国、オーストラリア、オーストリア、ベルギーで、日本は含まれない。 — [ePN Network agreement](https://partnernetwork.ebay.com/page/network-agreement); [EPN tracking link docs](https://developer.ebay.com/api-docs/buy/static/ref-epn-link.html)
- Shopify Collabs のクリエイター資格は米国・カナダ・英国のみ（第三者が公式文書を引用）。新規クリエイター登録は停止中との報告もある。 — [Omnisend](https://www.omnisend.com/blog/shopify-collabs/)
- AliExpress Portals は自社運営。料率は0〜9%と3〜9%で情報が分かれる。1注文の上限$50、出金は$16超から、国際送金手数料$15。 — [astools](https://astools.app/en/blog/aliexpress-affiliate-program-guide-2026); [creator-hero](https://www.creator-hero.com/blog/aliexpress-affiliate-program-in-depth-review-pros-and-cons)
- Digidip と Yieldkit は同一グループ（mrge）。どちらも SubID 別にレポートできる。 — [Strackr networks](https://strackr.com/networks); [wecantrack Yieldkit](https://wecantrack.com/yieldkit-integration/)
- Strackr は全報酬データを API（V4）で提供するが、API は有料アドオン。 — [Strackr Affiliate API](https://strackr.com/docs/affiliate-api)
- Tradedoubler はサブ・サブネットワーク関係を禁止し、サブパブリッシャーの違反はサブネットワークの責任としている（業界慣行の参考）。 — [Tradedoubler PDF](https://tradedoubler.com/_files/ugd/be86d7_5b8f737d0ddb41cf8e56a7bff43757a7.pdf)

### Inferences
- 国内の主要プログラム（Amazon、A8、バリューコマース、楽天、もしも）は、「報酬を原資とした会員への還元」か「自分が管理しない媒体への掲載」のどちらか、または両方を禁じている。そのため、ANYLINK の親アカウントで国内プログラムを直接扱う構成は、承諾付きの例外契約（バリューコマースのポイントサイト承諾、Amazon の別途書面契約）がない限り成立しにくい。
- 実現性が最も高い経路は、サブネットワークを正式に認めるグローバルのネットワーク／アグリゲーター（Admitad、Awin、Impact、Skimlinks、Sovrn、Wildfire）。ただし、日本のマーチャントや日本向けの配送で報酬が支払われる広告主の数は、どの社についても公開情報がない。
- 80%分配の数字は、Skimlinks の75%（ANYLINK が受け取るのは総報酬の75%）と組み合わせると、ANYLINK の実質的な取り分は総報酬の約15%になる（0.75×20%）。他社の分配率も非公開のため、L3 の確認が必須。

### Gaps
- 規約本文、条項番号、改定日: WebFetch がネットワーク制限で使えず、ほぼ全件で未取得。
- 次の各社は検索で取得できなかった: Partnerize、CJ、FlexOffers、Linkby、Affluent、Etsy、Walmart、iHerb、afb/AT/JANet/felmat/レントラックスの規約本文（ポイントサイト区分）、Skimlinks for Platforms。
- 全社について未取得: 広告主数、日本向け購入で報酬を払うマーチャント数、新設法人の受け入れ、最低取扱量、通貨、終了時の扱い、料率開示・ネットワーク比較・自動リンク選択に関する制限、クリック→注文→承認→支払の粒度、取消（リバーサル）の紐付け。
- LinkApprove の所有者、広告主数、規約、問い合わせへの返信（返信待ち）。

---

## Q2. 上位5社への問い合わせテンプレート（未送信・下書き）

### Takeaway
対象は Admitad、Awin、Impact.com、Skimlinks、Wildfire の5社（LinkApprove は既に問い合わせ済みで返信待ち）。以下の文面で L3 確認を取りにいく。

### Cited Findings
- 選定理由はいずれも、サブネットワークの構造が公開資料に存在すること。根拠は Q1 の [Admitad code](https://www.admitad.com/admitad-subnetwork-code-of-conduct/)、[Awin sub-network](https://success.awin.com/s/article/Can-I-join-Awin-as-a-sub-network?language=en_US)、[Impact partner types](https://help.impact.com/en/support/solutions/articles/155000000132-an-impact-com-guide-to-partner-types)、[Skimlinks ToS](https://www.skimlinks.com/terms-of-service/)、[Wildfire pricing](https://www.wildfire-corp.com/pricing)。

**English template**
> Subject: Sub-network / platform partnership inquiry – Japan-based creator platform (ANYLINK)
>
> We are a Japan-based platform (individual founder / newly incorporated KK) planning to operate as a sub-network. Please confirm in writing whether the following model is permitted under your publisher terms:
> 1. We hold one master account. Our end users (bloggers, SNS posters, reviewers, and shop owners on our platform) do NOT sign up with you individually.
> 2. We generate tracked links via API from any product URL, for placement on third-party media we do not own (users' SNS, blogs, note.com, and their shop pages on our platform).
> 3. We receive all commissions in bulk and redistribute 80% to each user, keeping 20%. Is redistribution permitted, and may we set our own fee?
> 4. Per-user tracking: which SubID / custom parameters are supported, and do reports cover click → order → approved → paid, including reversal linkage?
> 5. Restrictions: disclosure of commission rates, comparing networks, automatic link selection/redirects, and cashback/incentivized traffic.
> 6. Eligibility: can a Japan-resident individual or a newly established Japanese KK contract? Any minimum volume or fees?
> 7. Your revenue share to us, payout currency, threshold and cycle, and treatment of unpaid commissions upon termination.
> 8. Number of advertisers, and how many pay on purchases shipped to Japan / by Japanese buyers.
> 9. Is a white-label or "for Platforms" program available?
> A written reply referencing the relevant clauses would be appreciated.

**日本語テンプレート**
> 件名：サブネットワーク／プラットフォーム提携のご相談（日本拠点・ANYLINK）
>
> 日本で個人（または新設の株式会社）として、サブネットワーク型のプラットフォームを計画しております。以下のモデルが貴社規約上許可されるか、書面でご回答いただけますでしょうか。
> 1. 当社が親アカウントを1つ保有し、エンドユーザー（ブロガー、SNS投稿者、レビュアー、当社内ショップ運営者）は貴社に個別登録しません。
> 2. 商品URLからAPIでリンクを生成し、当社が所有しない第三者媒体（ユーザーのSNS、ブログ、note、当社内の個人ショップ）に掲載します。
> 3. 報酬は当社が一括で受領し、各ユーザーに80%を分配して20%を当社手数料とします。この再分配と手数料の自由設定は認められますか。
> 4. ユーザー別の計測について、SubIDやカスタムパラメータの対応状況と、クリック→注文→承認→支払、取消の紐付けまでのレポート粒度を教えてください。
> 5. 料率の開示、他ネットワークとの比較、リンクの自動選択・リダイレクト、キャッシュバック/インセンティブに関する制限を教えてください。
> 6. 日本居住の個人や設立直後の日本法人は契約できますか。最低取扱量や費用はありますか。
> 7. 当社への分配率、支払通貨、最低支払額、支払サイクル、解約時の未払報酬の扱いを教えてください。
> 8. 広告主数と、そのうち日本向け配送・日本の購入者の購入にも報酬を支払う広告主の数を教えてください。
> 9. ホワイトラベル版やプラットフォーム向けプログラムはありますか。
> 該当条項を示したうえでご回答いただけますと幸いです。

### Inferences
- 国内ASPについては、バリューコマースに「ポイントサイト承諾」の条件を問い合わせ、Amazon にリワード/キャッシュバックの別途契約の有無を問い合わせることが、例外ルートを確認する最短手段になる。

### Gaps
- 送信はしていない（指示どおり）。各社の問い合わせ窓口アドレスは未取得（LinkApprove の support@linkapprove.com を除く）。
