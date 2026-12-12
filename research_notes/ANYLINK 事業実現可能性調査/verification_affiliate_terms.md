# ANYLINK アフィリエイト規約の一次ソース検証（affiliate_supply.md の検証版）

- 調査日: 2026-12-12
- 方法: 各社の公式ページを curl で全文取得した。JavaScript で描画される Awin ヘルプセンターは、ヘッドレスブラウザで本文を取得した。引用はすべて取得した原文からの抜粋である。
- 証拠レベル: **L2** = 条文や公式ヘルプの本文を直接読んだもの。L1 = 二次情報だけのもの。L3（企業からの書面回答）は今回もなし。
- 判定（ANYLINK モデルに対して）: **許可 / 条件付き許可 / 禁止 / 規定なし**
- ANYLINK モデル: 親アカウント1つで、利用者のSNS・ブログ・note・プラットフォーム内ショップに置くリンクを生成する。報酬は一括で受け取り、80%を利用者に分配する。利用者はASPに登録しない。
- メール送信、フォーム送信は一切していない。

---

## 0. 前回結論との照合（サマリー）

| # | 対象 | 前回（affiliate_supply.md）の結論 | 今回の検証結果 | 区分 |
|---|---|---|---|---|
| 1 | Amazon.co.jp | 還元は禁止（US版で確認、JPは同趣旨とみられる）。未登録サイトは解除の可能性。不可 | JP版の参加要件6(g)で還元禁止を原文確認した。さらに**サブタグを特定エンドユーザーに紐付けることも禁止**（参加要件2(b)）。利用者別の計測そのものが規約違反になる。運営規約は2026/4/20改定 | **確認＋強化**（禁止） |
| 2 | 楽天アフィリエイト | 第三者媒体は禁止（解説記事ベース）、還元は未確認 | ガイドラインの原文で「パートナー様本人が管理運営を行っていないウェブサイト、SNS」を掲載禁止サイトと確認。還元を直接禁じる条文はない。ただし「楽天グループと競合…するサービスの提供」を禁止している。報酬は楽天ポイント・楽天キャッシュが基本。法人パートナー向けの別規約があり、例外の余地がある | **確認**（禁止）。還元は「規定なし（間接的に禁止の可能性）」 |
| 3 | A8.net | 第三者媒体・還元ともに禁止。不可 | 両方とも原則禁止で、どちらにも「**ファンコミが認めた場合はこの限りではない**」という但し書きがある。さらに共通規約は「メディアサイト」の定義に、メディアが募集・契約した個人・法人を含めている。第三者利用の許諾条項（9.2）もある。規約改訂日は2026年12月1日 | **修正**（禁止 → 条件付き許可、要事前承認） |
| 4 | バリューコマース | 還元は原則禁止、承諾ルートあり（ポイントサイト） | 還元条項を原文で確認した。加えて第11条に「**ネットワークメディア**」条項があることが分かった。自己が管理する第三者メディアに本プログラムを使わせる場合は、当社承諾と誓約書の提出、毎月のリスト提出が条件になる。つまり**国内ASPで唯一、サブネットワーク運用の正式手続が規約にある**。サービス名は「NAINS AFFILIATE（旧バリューコマース アフィリエイト）」に変わっている。最終改定は2025年7月16日 | **修正**（原則不可 → 条件付き許可） |
| 5 | Admitad | 構造は可（L2）、日本は未確認 | 行動規範を原文で確認した。Ad Space ID の付与（API）が必須で、多重転売（Layering）は禁止。グローバル規約は UAE 法人（Admitad International FZ-LLC）が当事者で、登録には「UAE法に準拠した広告のライセンス・許可」が要件になっている。日本居住者の可否は明記なし | **確認**（条件付き許可）。日本の可否は未確認のまま |
| 6 | Awin | 構造は可、日本は未確認 | 原文で確認した。**インセンティブ・キャッシュバック型は別アカウントに分ける**ことが要件として明記されている（つまり認められている）。sub-subnetwork は禁止。支払通貨は10種で JPY は含まれない（Payoneer 経由なら現地通貨受取が可能） | **確認＋追加** |
| 7 | Impact.com | 構造は存在、ブランドごとに承認 | 「単一主体として参加し、配下に分配する」という定義を原文で確認した（ヘルプ記事。規約ではない）。Amazon Seller 案件では、利用者個人に紐付く SharedID は使わないよう明記されている | **確認**（L2はヘルプ記事レベル） |
| 8 | Skimlinks | 75/25 分配（第三者）、規約は Publisher Hub 参照 | 規約原文で確認した。「Property」は**Publisher（または関連会社）が管理・運営するサイト・アプリ**と定義され、承認済み Property 以外では使えない（3.1）。インセンティブ付きのトラフィックは Program Policies で禁止。最低支払額 ¥8000。分配率は規約に記載なし。規約の最終更新は2025-05-19 | **修正**（未確認 → 現行の標準規約では禁止。Shopping Platforms 向けの個別契約は未確認） |
| 9 | Wildfire | 還元型アプリ向け商品は存在、日本は未確認 | 価格ページで、収益分配・初期費用・月額費用、「Monthly payouts to end users」を確認した。利用規約は support.wildfire-corp.com にあり、ネットワーク制限で取得できなかった | **確認**（L2は価格ページのみ）。規約は未検証 |
| 10 | LinkApprove | CPAネットワーク、所有者不明、返信待ち | 公式サイトとパートナー規約を確認した。正体は**クリエイター向けのサブアフィリエイト・ネットワーク**で、運営は LinkApprove LLC（米国ミズーリ州）。パートナーへの分配は最大90%、支払は USD/GBP/EUR、PayPal・Wise・USDT など。**上流ネットワーク名は開示しない方針**。キャッシュバック・インセンティブは書面承認制。ANYLINK が参加すると、サブネットワーク配下にさらにサブネットワークを置く多重構造になる | **修正**（不明 → 供給源としては不適の可能性が高い） |

**全体として:** 国内では「承諾を前提とした例外ルート」が前回の想定より明確に規約上に存在した（バリューコマースのネットワークメディア条項、A8 の「ファンコミが認めた場合」）。一方、Amazon は利用者別トラッキング自体が禁止と分かり、前回より厳しい。

---

## 1. Amazon アソシエイト（Amazon.co.jp）

| 項目 | 内容 |
|---|---|
| URL | https://affiliate.amazon.co.jp/help/operating/agreement （運営規約）／ https://affiliate.amazon.co.jp/help/operating/policies （プログラム・ポリシー。「アソシエイト・プログラム参加要件」はこのページ内に収録） |
| タイトル | Amazonアソシエイト・プログラム運営規約／アソシエイト・プログラム・ポリシー |
| 改定日 | 運営規約「改定日: 2026/4/20」。ポリシーのページに日付表示はない |
| 注記 | https://affiliate.amazon.co.jp/help/operating/participation は本文が空だった（JS描画）。参加要件の本文はポリシーのページから取得した |

| 論点 | 条項 | 引用（原文） | 判定 |
|---|---|---|---|
| (a) 非所有媒体 | 運営規約 第1条 | 「乙のウェブサイト、ソーシャルメディアコンテンツまたはオンライン・ソフトウェア・アプリケーション（以下、乙の「サイト」といいます。）」 | 禁止（「乙のサイト」に限られる） |
| (a) | 参加要件 1 | 「申込フォームには、乙のサイトを特定する必要があります。」 | 同上 |
| (a) | 参加要件 2(b) | 「全ての特別リンクは、乙のサイトから直接アクセスしなければなりません。」 | 同上 |
| (a)(c) | 運営規約 第12条 | 「乙が本規約に定める事項に関連する行為を他の個人または団体が行うことを承認、支援、奨励または促進した場合、乙がその行為を自ら行ったとみなされます。」 | 利用者の違反は ANYLINK の違反になる |
| (b) 還元 | 参加要件 6(g) | 「乙は、特別リンクの使用に伴い、いかなる個人または団体に対しても、対価、報酬またはインセンティブ（金銭、リベート、割引、ポイント、慈善団体その他の組織への寄付その他の便益を含みます。）を提供しないものとします。例えば…「報奨」またはロイヤルティプログラムを実施することはできません。」 | **禁止** |
| (c) 利用者別計測 | 参加要件 2(b) | 「いかなる場合も、乙はサブタグ、その他アソシエイト・プログラムに関連して提供されたID又は報告を、乙のサイトの特定エンドユーザと関連付けることはできません」 | **禁止**（利用者ごとの成果計測ができない） |
| (c) 再配布 | 参加要件 6(b) | 「プログラム・コンテンツやCreators API、データフィードを使用、統合もしくは表示するいかなるアプリケーションも、販売、再販売、再配信、サブライセンスまたは譲渡しないものとします。」 | 禁止 |
| (c) 他者の取引 | 参加要件 6(k) | 「他の個人または団体を代理して、アマゾン・サイトにおいて注文…に関与してはなりません。また、他の個人または団体がかかる行為をするのを承認、支援または奨励してはなりません。」 | 参考 |
| (d) 参加資格 | 運営規約 前文 | 「参加するまたは参加しようとする個人または企業（以下…「乙」…）」。日本の契約主体はアマゾンジャパン合同会社、準拠法は日本法、管轄は東京地裁（別紙1・2） | 許可（日本の個人・法人とも可） |
| (e) 支払 | 紹介料率表 6 | 「各暦月末から約60日以内に…アマゾン・サイトの初期設定通貨で…支払います。」最低額は振込5,000円、ギフトカード500円（上限120,000円）、小切手は利用不可 | — |
| 参考 | 参加要件 4 | 電子メール・SMS・自身のSNSのDMへの掲載は、オプトインを条件に可 | — |

**US版との比較:** https://affiliate-program.amazon.com/help/operating/participation/ の第14項に同じ文言がある。「You will not offer any person or entity any consideration or incentive (including any money, rebate, discount, points, donation to charity or other organization, or other benefit) for using Special Links」。サブタグ条項も同一（US Program Policies）。「Under no circumstances may you associate any sub-tag, other ID or reporting … with a specific end user of your Site」。JP版とUS版は実質同一（L2）。

**判定: 禁止（L2）。** 別途の書面契約による例外を示す文言は、規約中に見当たらなかった。

---

## 2. 楽天アフィリエイト

| 項目 | 内容 |
|---|---|
| URL | https://affiliate.rakuten.co.jp/guideline/terms/ （パートナー規約）／ https://affiliate.rakuten.co.jp/guideline/rule/ （ガイドライン：禁止事項・支払ルール） |
| 改定日 | パートナー規約は2003年5月1日制定、最終改定2022年2月1日。ガイドラインは「更新日：2025/6/26」 |

| 論点 | 条項 | 引用（原文） | 判定 |
|---|---|---|---|
| (a) | 規約 第2条(6) | 「「アフィリエイトメディア」とは、パートナーが自ら運営管理するウェブサイト、アプリケーション、その他…当社が指定する媒体をいいます。」 | 禁止 |
| (a) | 規約 第5条1項 | 「アフィリエイトリンクを設置するアフィリエイトメディアの登録を行うものとします。」 | 同上 |
| (a) | ガイドライン「アフィリエイトリンク等の掲載が禁止されるサイト等」 | 「パートナー様本人が管理運営を行っていないウェブサイト、SNS、メーリングリスト又はメールマガジン等」「楽天アフィリエイトへパートナー登録…いただいてないサイト」 | **禁止** |
| (a) 補足 | ガイドライン SNS | 認定SNS（Instagram、X、YouTube、楽天ROOM、TikTok、Pinterest、Lemon8、Facebook、Threads、moflog）以外は禁止。「各種ブログサービス(Amebaブログ、noteなど)…の利用は可能」 | 本人運営に限り可 |
| (b) 還元 | 該当条文なし | 報酬還元を直接禁じる条文は見当たらない。ただしガイドライン「その他の禁止行為」に「楽天アフィリエイトを利用して当社または当社のグループ会社と競合しまたは競合する可能性のあるサービスを提供すること」がある（楽天リーベイツ・ポイントモールと競合するキャッシュバック型には抵触しうる） | 規定なし（間接的に禁止の可能性） |
| (c) | ガイドライン | 「パートナー様のリンク経由で、知人、親戚、商業的使用、請負業者、ビジネス関係者などの第三者と協力して付与対象成果を発生させる行為」は禁止。「1つのサイトを2つ以上の楽天アフィリエイトアカウントで運用すること（但し、楽天が認めた一部法人パートナー様においてはこの限りではない）」 | 禁止。法人の例外余地あり |
| (d) | 規約 第3条 | 「本サービスの利用は会員のうち次項の登録を行った者に限る」（楽天会員が前提）。ガイドラインに「法人パートナー様に関してはパートナー規約（法人用）に基づく」とある | 個人は可。法人は別規約（未取得） |
| (e) | 規約 第4条2項、ガイドライン | 支払方法は現金・楽天ペイ残高（楽天キャッシュ）・楽天ポイントの振り分けで、当社の裁量。現金（銀行振込）は「3カ月連続で月間3,001円（楽天ペイ残高）以上の成果報酬を受け取られている」方が対象。同一ユーザーからの購入による成果報酬は1ユーザーあたり月3,000円が上限 | — |

**判定: 禁止（L2）。** 例外がありうるのは「楽天が認めた法人パートナー」に限られる（法人用規約は未取得）。

---

## 3. A8.net（株式会社ファンコミュニケーションズ）

| 項目 | 内容 |
|---|---|
| URL | https://www.a8.net/compliance/media-userpolicy.php （メディア会員利用規約）／ https://www.a8.net/compliance/prohibited-matter.php （禁止事項） |
| 改定日 | ページ末尾に「2026年12月1日規約改訂」（前回メモの2026-09-01から更新されている） |

| 論点 | 条項 | 引用（原文） | 判定 |
|---|---|---|---|
| (a) | 共通規約 3.9（定義） | 「メディアサイト：メディアが管理・運営するウェブサイト又はアプリケーション。また、**メディアが募集又はメディアの責任において広告掲載等に関する必要な契約を締結した個人、法人、又は団体もこれに含む**。」 | 構造上の受け皿あり |
| (a)(c) | 共通規約 9.2 第三者の利用 | 「利用者が、ファンコミの許諾を得て、第三者に本サービスを利用させる場合（…メディアが第三者に更に広告配信を委託した場合の委託先を含む）、当該第三者にも、本共通規約等を遵守させる義務を負う」 | 条件付き許可 |
| (a) | 共通禁止行為 8.1.4 | 「ファンコミに届け出たサイト、アプリ等以外での媒体に広告を掲載すること。」（柱書に「ファンコミが特に認めた場合を除き」） | 条件付き |
| (a) | A8.netメディア追加：登録外サイト・アプリケーションへの広告掲載の禁止 | 「メディア自身で管理・運営を行っていないサイト・アプリケーションへの広告掲載の禁止…但し、ファンコミが認めた場合はこの限りではない。」個人宛メール・SNSメッセージも禁止 | **条件付き許可（要承認）** |
| (b) | 共通禁止行為 8.1.8 | 「ユーザーに、ファンコミが承認した範囲を超えたインセンティブ（独自のポイント等）を付与すること（クリックによるインセンティブ付与は一切、不可）」 | 条件付き（承認範囲内のみ） |
| (b) | メディア追加：成果報酬行為の依頼の禁止 | 「金品やポイント…等何らかの対価と引き換えにクリックや申込をさせること…の禁止。」 | 利用者への購入誘引としての還元は禁止 |
| (b) | メディア追加：成果条件の公開の禁止 | 「メディア会員登録しないと閲覧不能な情報（広告主名やプログラム名、成果条件や成果報酬額…）の公開…の禁止。」 | **注意**: 利用者に料率を見せる UI は抵触しうる |
| (d) | メディアの資格 3.1.2／3.1.7／3.1.8 | 担当者が18歳以上。「ファンコミが特に認めた場合を除き、登録されたメディアサイトが日本語で構成されていること」。「アカウント名義と成果報酬の振込先口座名義が同一であること」 | 許可（日本法人可） |
| (e) | メディア向け 成果報酬の支払 | 「毎月末締め切り翌々月15日払い」。振込手数料はメディア負担。最小額に満たない場合は繰延。退会時の事務手数料1,000円（税別） | — |

**判定: 条件付き許可（L2）。** 第三者媒体、インセンティブ、第三者利用のいずれもファンコミの承認が前提。承認がなければ禁止。

---

## 4. バリューコマース（NAINS AFFILIATE、旧バリューコマース アフィリエイト）

| 項目 | 内容 |
|---|---|
| URL | https://www.valuecommerce.ne.jp/st_affiliate/terms.html |
| タイトル | 「NAINS AFFILIATEプログラム アフィリエイトサイト運営者利用規約」（運営はバリューコマース株式会社） |
| 改定日 | 最終「2025年7月16日改定」 |

| 論点 | 条項 | 引用（原文） | 判定 |
|---|---|---|---|
| (a)(c) | 第11条（管理者責任）ネットワークメディアの項 | 「アフィリエイトサイト運営者が、自己の管理する第三者メディア（以下「ネットワークメディア」といいます。)に対して本プログラムを利用させる場合には、当社の承諾を必要とし、当社の定めた様式による誓約書を提出するものとする」 | **条件付き許可** |
| (c) | 同上 | 「ネットワークメディアに関する当社の定めた様式によるリストを毎月1回もしくは当社からの求めに応じて、随時提出すること」。違反時は「自らが違反した場合と同様の責任を負う」。損害賠償の義務もある | 義務（リスト提出・連帯責任） |
| (a) | 第14条（禁止行為）アフィリエイトサイト以外のメディアでの広告掲載 | 「アフィリエイトサイト運営者以外の第三者が運営するメディアおよびそれに類するメディア　ただし、事前に当社および広告主が承諾した場合は、この限りではありません。」「SNS…への投稿。ただし、事前に当社および広告主が承諾した場合は、この限りではありません。」 | 条件付き（**広告主の承諾も必要**） |
| (b) | 第14条 報酬還元 | 「アフィリエイトサイト運営者は、報酬を原資として、自己の会員もしくはそれに準じるアフィリエイトサイトのユーザーに対し、利益を付与することはできないものとします。ただし、当社が当該付与を承諾した場合は、この限りではありません。」 | 条件付き許可 |
| (b) | 第4条（登録解除事由） | 「第三者から受取る現金、電子マネー、ポイント、マイレージなど…を原資として、自己の会員もしくはそれに準じるユーザーに対し、利益を付与している場合(ただし、当社が承諾した場合を除きます。)」 | 同上 |
| (b) 参考 | 法人向けページ https://www.valuecommerce.ne.jp/commonalty_media/ | 「会員組織をお持ちのメディアでは会員向けのインセンティブとして…ご活用をいただいています。」 | 会員インセンティブ型の利用実績を公式に示している |
| (d) | 第3条 | 代理店が運営者に代わって申し込める規定あり（日本法人の参加は前提） | 許可 |
| (e) | 第9条 | 「毎月月末に計算され…翌々月の15日…指定する金融機関口座へ支払う」。報酬合計1,000円未満は繰越。口座名義は契約者名と一致が必要（第6条） | — |
| 参考 | 第14条 自己購入 | 自己購入はバリューポイントクラブ経由に限る | — |

**判定: 条件付き許可（L2）。** ネットワークメディアの承諾、報酬還元の承諾、第三者メディアやSNSへの掲載に対する当社と広告主の承諾、の3点がそろえば、ANYLINK 型が規約上成立しうる唯一の国内ASP。ポイントサイト区分の専用ガイダンスページは、サイトマップを確認したが見つからなかった。

---

## 5. Admitad

| 項目 | 内容 |
|---|---|
| URL | https://www.admitad.com/admitad-subnetwork-code-of-conduct/ ／ https://www.admitad.com/terms-for-publishers-uae/ |
| 改定日 | どちらのページにも日付表示なし |
| 契約主体 | Admitad International FZ-LLC（UAE）。準拠法は UAE 法（規約14.3） |

| 論点 | 条項 | 引用（原文） | 判定 |
|---|---|---|---|
| (a)(c) | Code 2. Definitions | "Subnetwork – an Admitad partner … that acts as an intermediary, aggregating Advertiser offers for third-party traffic sources … Such sub-publishers are not registered with the Admitad Partner Network and interact with it solely through the SubNetwork." | **許可（構造）** |
| (c) | Code 3.1 | "subnetworks are required to pass a unique identifier for the ultimate traffic source (Sub-publisher) for every click and action … you must use the register-specific Ad Spaces tool via API" | 条件（利用者ごとに Ad Space ID を付与） |
| (c) | Code 3.2 | Traffic Quality Check の際は48時間以内に詳細（スクリーンショット、トラフィックの仕組み、URL）を提出 | 条件 |
| (c) | Code 4.1／4.2 | "the Subnetwork assumes full responsibility for the pre-moderation and vetting of its Sub-publishers" ／ "any violation committed by a Sub-publisher … is treated by Admitad as a violation by the Subnetwork itself." | 連帯責任 |
| (c) | Code 5 | "Reselling of Resellers (Layering)" を禁止 | 多重構造は不可 |
| (b) | 規定なし | Code・Terms ともにサブパブリッシャーへの報酬分配・キャッシュバックを禁じる条文はない（サブネットワークの定義上、分配を前提としている） | 規定なし（構造上は許容） |
| (d) | Terms 1.2 | "Registration is only available to persons who have reached the age of 18 and have the needed licenses or permits to advertise and promote in compliance with the laws of the UAE." | **未確認**（日本法人の扱いは明記なし） |
| (e) | Terms 6.3／6.5／6.10 | 出金申請から最大45営業日以内に支払う。最低出金額に達していることが条件。月間の出金上限を設定できる | 通貨は本文に記載なし |
| 注意 | Terms 12.2 | "The Publisher must pay an AED 50,000 penalty for each case of violations described in Clause 5" | 違反1件あたりの違約金が高額 |
| 注意 | Terms 4.15 | 契約期間中と終了後6か月は、広告主との直接取引を禁止 | — |

**判定: 条件付き許可（L2）。** 日本居住者・日本法人の契約可否は L3 で確認が必要。

---

## 6. Awin

| 項目 | 内容 |
|---|---|
| URL | https://success.awin.com/s/article/Can-I-join-Awin-as-a-sub-network?language=en_US （JS描画。ブラウザで本文を取得）。ほかに https://success.awin.com/s/article/What-are-the-requirements-for-joining-the-Awin-network?language=en_US 、 https://success.awin.com/s/article/What-are-the-payment-thresholds?language=en_US 、 https://success.awin.com/s/article/International-Payment-Method-FAQs?language=en_US |
| 改定日 | 記事に日付表示なし |
| 注記 | 記事内で参照されている "Awin Subnetwork Code of Conduct" の本文は、リンク先（awin.com）が許可ホスト外のため未取得 |

| 論点 | 見出し | 引用（原文） | 判定 |
|---|---|---|---|
| (a)(c) | Awin's Subnetwork publisher requirements | "A Subnetwork publisher operates one or more Awin accounts to manage and track the activity of their own group of publishers (referred to as sub-affiliates or sub-publishers)." | **許可（構造）** |
| (b) | 1. Account setup and transparency | "Separate activity types (e.g. content vs. incentives vs. toolbar) into distinct Awin accounts." 例として "Subnetwork XYZ – Incentives / Cashback / voucher partners" | **条件付き許可**（インセンティブは別アカウント） |
| (c) | 同上 | "Not onboard other subnetworks under your own subnetwork (sub-subnetworking is prohibited)." | 多重構造は禁止 |
| (c) | 2. Subpublisher identification | "Use the clickref parameter to uniquely identify the subpublisher responsible for each transaction." "Pass the source page URL in the extr parameter" | 条件 |
| (c) | 3. Compliance | "Assuming full responsibility for any rule violations by your subpublishers." 違反通知への応答は24時間以内、解決は48時間以内 | 連帯責任 |
| (c) | 4. Banned URLs | 禁止URLリストを毎月受領する。サブパブリッシャーのブラックリスト・ホワイトリスト運用ができること | 条件 |
| (d) | Requirements for joining | "Be at least 18 years old." 宣伝スペースを持っていること。国の制限は記載なし | 規定なし（日本は未確認） |
| (e) | Payment thresholds | 最低支払額 £20／€20／$20（その他の通貨は$20相当）。"Payments are processed twice per month." | — |
| (e) | International Payment FAQs | "Awin supports ten currencies: USD, EUR, GBP, AUD, CAD, SEK, DKK, NOK, CHF, and PLN." 国際送金は Payoneer 経由で、現地通貨での受取が可能 | JPY建ての口座はない |

**判定: 条件付き許可（L2、ヘルプセンター記事）。** 報酬分配そのものを明示的に扱う記述はないが、サブネットワーク区分の定義上、分配を前提としている。

---

## 7. Impact.com

| 項目 | 内容 |
|---|---|
| URL | https://help.impact.com/en/support/solutions/articles/155000000132-an-impact-com-guide-to-partner-types （リダイレクト先は https://help.impact.com/brand/.../an-impactcom-guide-to-partner-types）、 https://help.impact.com/partner/.../sub-id-and-shared-id-parameters-explained-for-partners 、 https://help.impact.com/partner/.../track-your-sub-affiliate-traffic-as-a-seller-partner 、 https://help.impact.com/partner/.../payout-setup/withdraw-funds-to-your-bank-account.md |
| 改定日 | Partner types は「Last updated 10 days ago」、SubID は「Last updated 1 month ago」（2026-12-12時点の表示） |
| 注記 | パートナー向け利用規約（impact.com 本体ドメイン）は許可ホスト外で未取得 |

| 論点 | 見出し | 引用（原文） | 判定 |
|---|---|---|---|
| (a)(b)(c) | Sub-affiliate networks | "The sub-affiliate network joins a partner program as a single entity, representative of all the sub-affiliates that are housed within their network. Commissions collected by the network are passed down to respective sub-affiliates for their revenue share of promotions." | **許可（区分の定義）**。ただしブランドごとの契約による |
| (b) | Traditional affiliates | "Cashback: Where customers receive a percentage or fixed amount of cashback…" "Loyalty: Where customers earn rewards or points…" | キャッシュバック型も正式な区分 |
| (c) | SubID/SharedID | "Sub-affiliate networks: Track activity at the sub-affiliate level by populating PartnerId in the Sub ID or Shared ID field." | 条件 |
| (c) | Amazon Seller | "Per Amazon's guidelines, avoid using SharedID values tied to individual users or single clicks." 1リンクあたり10クリック以上でデータが表示される | Amazon 案件では利用者別の計測は不可 |
| (d) | 記載なし | 日本居住者の可否はヘルプに記載なし | 未確認 |
| (e) | Withdraw funds | 支払方法は国内EFT（ACH）、国際送金、PayPal。"The minimum supported threshold is $10 USD, or the equivalent in your local currency." 通貨はアカウント作成時に決め、後から変更できない | — |

**判定: 条件付き許可（L2はヘルプ記事。規約は未取得）。**

---

## 8. Skimlinks（Taboola グループ）

| 項目 | 内容 |
|---|---|
| URL | https://www.skimlinks.com/terms-of-service/ ／ https://www.skimlinks.com/program-policies/ ／ https://www.skimlinks.com/shopping-platforms/ |
| 改定日 | ToS と Program Policies の modified_time はいずれも2025-05-19（ページのメタ情報） |
| 準拠法 | 米国外のパブリッシャーは英国法（22.1.2） |

| 論点 | 条項 | 引用（原文） | 判定 |
|---|---|---|---|
| (a) | 2.1 定義 | "“Property” or “Properties” any and all internet websites, mobile websites, and mobile applications controlled or operated by Publisher and/or its corporate affiliates." | 非所有媒体は対象外 |
| (a) | 3.1 | "Publisher's registration for the Service is specific to the Properties set out in Publisher's application and it may not use the Service in relation to any Property other than those for which it has Skimlinks' prior permission." | **禁止**（事前許可があれば別） |
| (a) 補足 | 4.1.1 | "The Service will affiliate any existing, unaffiliated Merchant links (added by Publisher or in user-generated content) found on the Properties" | 自社 Property 上の UGC（例: 自社内ショップのページ）は対象 |
| (b) | Program Policies | 違反行為として "Generate impressions, clicks, or transactions through any means other than those initiated by non incentivized end users." | **禁止**（インセンティブ付きトラフィック） |
| (c) | 5.1.3 | "must not sell, transfer, sublicense or otherwise disclose its login or API key" | 再配布は不可 |
| (c) | Program Policies | "Operate multiple accounts without express written consent from Skimlinks." | 書面同意が必要 |
| (d) | Program Policies Traffic Geography | "Skimlinks currently monetizes traffic exclusively from North America, Europe and APAC." 制裁対象国以外は所在地の制限なし | 許可（APACトラフィック） |
| (e) | 7.1／7.2 | 支払は当月末から92日以内、またはマーチャント等からの受領後30日以内。"less than $65 / £50 / €55 / ¥8000 … in any month (the “Minimum Threshold”)" | — |
| 分配率 | 定義 | "“Publisher Revenue” Publisher's share of the Total Revenue, which may be viewed in the Publisher Hub." | 規約に%の記載なし（前回の75%は第三者情報のまま） |
| 参考 | Shopping Platforms 頁 | "One integration. One contract." Deal・Wishlist・Payment の各プラットフォーム向け。"incentivizing and simplifying the path to purchase" という表現がある | 個別契約の存在を示唆（未確認） |

**判定: 標準規約では禁止（L2）。** Shopping Platforms 向けの個別契約は存在を示唆する記述のみで、条件は未確認（L3が必要）。

---

## 9. Wildfire Systems

| 項目 | 内容 |
|---|---|
| URL | https://www.wildfire-corp.com/pricing |
| 改定日 | 不明 |
| 注記 | 利用規約（https://support.wildfire-corp.com/migration/for-wildlink-users/terms-of-use）は許可ホスト外で未取得。/terms と /contact は404 |

| 論点 | 引用（原文） | 判定 |
|---|---|---|
| (b) | "Our incentives are aligned because we both share a percentage of the revenue generated by your customers' e-commerce purchases…" "This revenue share is the primary source of revenue for Wildfire." | 許可（事業モデルそのもの） |
| (b) | "✔️ Creation and maintenance of white-labeled loyalty platform on behalf of partner" "✔️ Monthly payouts to end users" | 利用者への月次支払まで Wildfire が担う |
| 費用 | "Wildfire also charges a nominal setup fee … After that, a small monthly fee is added" | 初期費用と月額費用あり |
| (d) | トップページは「50,000 merchant programs」「Delivered globally」とのみ記載 | 未確認 |
| (a) | 規約未取得 | 規定なし（未確認） |

**判定: 条件付き許可（キャッシュバック・ロイヤルティ型として）。** ただし「利用者が自分の媒体に置くリンク」を許すかどうかは未確認（L2は価格ページのみ）。

---

## 10. LinkApprove

| 項目 | 内容 |
|---|---|
| URL | https://linkapprove.com/ ／ https://linkapprove.com/legal/partner-terms ／ https://linkapprove.com/legal/terms ／ https://linkapprove.com/faq ／ https://linkapprove.com/contact |
| 何者か | "A sub-affiliate network for creators and publishers. Get approved once, then promote 30,000+ affiliate programs across every major network"。運営は "LinkApprove LLC, at 117 South Lexington Street, Ste 100, Harrisonville, MO 64701, United States"（Partner Terms）。2024年から運営。トップページに "Now open to creators in the UK, EU and US" |
| 改定日 | Partner Terms と Site Terms はいずれも「Updated 2026-08-01」 |

| 論点 | 見出し | 引用（原文） | 判定 |
|---|---|---|---|
| (a) | Promotional methods you may use | "You can promote through channels you own or have a genuine right to publish on" | ANYLINK 利用者の媒体は対象外 |
| (a) | Your account, your channels | "Our approvals upstream are tied to the properties listed against your account, so promoting from a site, page, or channel you have not declared puts both your account and our standing on the networks at risk." | 禁止に近い |
| (b) | Conduct that is prohibited | "Incentivized traffic, cashback, loyalty points, and any reward-for-action model need our written approval before you run them." FAQ は "Incentivised traffic, cashback … are not accepted." と書いており、規約と FAQ で表現が食い違う | 条件付き（書面承認） |
| (c) | 構造 | LinkApprove 自身が上流ネットワークのサブネットワーク。ANYLINK が参加すれば sub-subnetwork になる（Awin は禁止、Admitad は Layering を禁止） | **実質不可** |
| 透明性 | Site Terms | "We refer to the upstream affiliate networks we are approved on in general terms rather than by name … we will not confirm specific network names on request" | 上流ネットワーク名を確認できない |
| (d) | FAQ | "partners in every country are accepted, though the programs available to you depend on where your audience is located" | 許可（ただし日本向けプログラムは不明） |
| (e) | Getting paid | 最低支払額は PayPal・Wise・Payoneer・USDT(TRC-20)・Bitcoin・Skrill で$100、ACH・銀行送金は$1,000。残高は USD・GBP・EUR。頻度は月次が既定（ティアに応じて日次〜隔週） | — |
| 分配 | Your share | "Partners receive up to 90 percent of the commission we receive. Read that as a ceiling rather than a default." | — |

**判定: 供給源としては不適の可能性が高い（L2）。** 自分の媒体に限る条項、多重サブネットワーク構造になる問題、上流ネットワーク名の非開示、暗号資産での支払の3点から、親アカウントの供給元には向かない。前回メモの「第三者ディレクトリ（ACH・銀行送金・PayPal、月次）」と「affpaying（USDT・BTC、日次〜）」の食い違いは、公式の支払条件（2026-08-01改定）で後者寄りに確定した。

---

## 11. 公式の問い合わせ窓口（公式ページに表示されているもののみ）

| 社 | 窓口 | 出典URL | 備考 |
|---|---|---|---|
| Admitad | General enquiries: **welcome@admitad.com** | https://www.admitad.com/contacts/ | ページ上は Cloudflare で難読化されており、復号して確認した。同ページに Help Center の "Get Support" リンクもある |
| Awin | パブリッシャー向け問い合わせフォーム https://success.awin.com/s/contactsupport （"This contact form is for publishers (affiliates) only."）。ほかにライブチャット（平日9〜20時 GMT） | https://success.awin.com/s/contactsupport | 記事ページのチャット用スクリプト内に publishersuccess@awin.com と global-livechat@awin.com（GDPR同意撤回用）が記載されている。本文に表示されるアドレスではない |
| Impact.com | Contact Support（チケット作成）https://app.impact.com/support/portal.ihtml?createTicket=true& | help.impact.com のヘッダー | ログインが必要とみられる。営業窓口（impact.com 本体）は許可ホスト外で未確認 |
| Skimlinks | 契約通知の宛先: **accounts@skimlinks.com**（ToS 12.1 "Notices to Skimlinks should be sent to"）。サポート: https://support.skimlinks.com/hc/en-us | https://www.skimlinks.com/terms-of-service/ ／ トップページのリンク | /contact/ と /contact-us/ は404。プラットフォーム提携専用の窓口は見つからなかった |
| Wildfire | Contact Us フォーム https://www.wildfire-corp.com/contact-us （HubSpot フォーム） | 同左 | メールアドレスの表示はない |
| バリューコマース（NAINS AFFILIATE） | 非会員向け https://aff.valuecommerce.ne.jp/inquiry/inquiryAsNonMember ／ 会員向け https://aff.valuecommerce.ne.jp/inquiry/inquiryAs | https://www.valuecommerce.ne.jp/contact/ | メールアドレスの表示はない |
| Amazonアソシエイト（JP） | お問い合わせフォーム https://affiliate.amazon.co.jp/contact | 同左 | 「本フォームはアソシエイト・プログラムに関する質問のみ」。登録メールアドレスの入力が必須で、実質的に会員向け |
| LinkApprove | **support@linkapprove.com**（"Everything. Support, advertisers, press." 1営業日で回答） | https://linkapprove.com/contact | 同ページに問い合わせフォームもある |

---

## 12. 未検証・残課題

- Awin Subnetwork Code of Conduct の本文、Impact のパートナー規約本文、Wildfire の利用規約、楽天の法人用パートナー規約：いずれもホスト制限、または公開ページが見つからず未取得。
- 日本居住者・新設KKの可否（Admitad、Awin、Impact、Wildfire）：規約に明記がなく、L3での確認が必要。
- 日本の購入者に報酬を支払う広告主の数：どの社も公開情報なし。
- Skimlinks の分配率（75%）：規約には記載がなく、第三者情報のまま。
- バリューコマースのネットワークメディア誓約書の様式と審査基準、A8 の「ファンコミが認めた場合」の運用実態：L3での確認が必要。
