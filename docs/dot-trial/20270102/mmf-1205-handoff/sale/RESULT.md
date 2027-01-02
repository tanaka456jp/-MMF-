# 外国株式・外国債券の通常売却・取得費0への丸め込み保留（限定V1）

固定親：専用0183e818319773d6e29d0cbcf75cc28afb1eba72、正式開発累積（独立）d14f98dee1cb1d310dbdf2cde917913989f5ffee。商品別参考計算のみ。正式申告・税務上の丸め・既存MMF計算・出力・保存処理・移管根拠は変更しない。

## 原因と再現条件
FxProductPeriodReplay.Replay（通常取引の連続期間）／CrossCheckRegisteredSlices（認証済み移管を挟む混在期間）は両方とも、ReadFillで数量・原本両通貨金額・日付・商品単位の一致を確認してからSpecialCalculation.Run→Calculator.Calculateを直接呼ぶ。Calculatorの部分売却は、外貨簿価f×売数量/保有数量、円貨簿価y×売数量/保有数量（全売却は簿価全額）で計算する。正の厳密取得費であってもCLR decimalの最小正量1e-28を下回り、ゼロに丸まる場合がある。従来は両軸の期末簿価が変わらない独立観測に一致すれば、取得費0の部分売却を参考結果として通せる。

具体的な合成境界：株数・外貨額面1e11（移管前後・合計も既存上限内）、部分売却1e-6、正の外貨または円貨取得簿価2e-12（既存12桁・範囲内）→厳密取得費2e-29、CLR decimal量子の半未満、モデルの結果0。購入単価1（株1当たり/債券額面100当たり）、実外貨売却金額1e-6または1e-8、円貨売却金額1とし、ブック上の数量・価格・原本金額の既存制約に整合。両軸正の対照は簿価200000→厳密配分2e-12、期末も既存12桁に整合。合成極端値であり市場・税制・実利用者について推定しない。

## 修正
両商品参照経路から同じprivate helper ApplyDocumentedOrdinaryを呼び、従来と同じSpecialCalculation.Runを一回呼ぶ。売却時のみ、売却前口座（一般／特定）の従来と同じ外貨配分式及び実際のEventResult.Details.Single().SaleCostの両方が正であることを要求。どちらか0なら具体的なInvalidDataExceptionで参考照合保留。正の非ゼロ配分・既存条件・通常買付／再投資／証跡読み込み／移管／全売却の算定は変更しない。一般に丸められた非ゼロ取得費の厳密性を認証するものではない。
正式側ManualFxReferenceReplay.cs e7310427b53788a2490e0204c8200d0a3dd74758にはMMFの同様の限定ガードが既にあるが、株式債券の通常取引では経由しない。今回の変更は独立したこの2経路の残存欠陥であり、同MMF経路への重複実装は行わない。

## 固定ソース・試験
- 専用：desktop/Mmf.Core/FxProductPeriodReplay.cs 元ae98ec8dff90be1fba1ca644fdc2b6833846863d → **88bc07860db9dc5f7ff99f5f4ffc37a22b9f86f8**；desktop/Mmf.Tests/FxProductPeriodTests.cs 元44a0c0d64bffac5375f011d5e5737ea86e9350a3 → **5507904dce3a2894181353e657761da822fb9c52**。
- 正式累積：同Replay元724e2e5f4de8cfa0f1f7b247aa7387ccd5640c8d → **30cb177e23da49169a1e90a46bda33e8812e1705**；同Tests元24280f5a78c27cd6f984f53a18a1aa2d4dc5fa50 → **0bbcdbae923058f8aebc0815c28fc58a24691707**。
- 両方：desktop/Mmf.Core/FxMixedProductPeriod.cs 元363ce7f299968640b8e42928b535b36671517915 → **4171d842e20c8a245a9705109f6e1e443bde79fb**、新desktop/Mmf.Tests/FxProductSaleAllocationFixture.cs **1b0f83de3ac5337c76845a20fff980b398e7cb3f**。ソース差分 dedicated-ALLOCATION.patch cd0847300a5d7cfd8da16bbb2de9d7597c8b1169 / formal-ALLOCATION.patch eba7b96a916e43892bc22632696a09b23088fd2f。既存FxProductPeriodTests.Run→新fixture呼び出し、その他のテストは削除しない。
- 新C# fixture：株式・債券×一般／特定×2軸それぞれ低／正常簿価＝16組。実SQLite WorkStoreに独立合成移管を登録し、旧Calculator結果（固定境界の量子）、Replay／CrossCheckRegisteredSlices／FxMixedPeriodPreview.FromOriginalsの公開入口3つ、固定履歴不変を試験するコード。総80 check呼び出し予定（5×16）。ただしCLR実行不可のため**C#は全件NOT_RUN**。期待値が合うというモデル結果のみであり、合格件数には含めない。
- 実行済み独立Python証跡：precision_probe.py 0a11dd642397605420887bdd493392e4b304b355、PRECISION_MODEL.json c478695fbadda353f9e8be1e44a80b137928844c。Fraction厳密比と96-bit/scale28最近偶数丸めの数値モデル。実OOXML（原本シート名・見出し・数量等は架空）16ファイルを作成、openpyxlとZIP XMLで正確な文字数値・増減を読み直し、別の実SQLiteモデル証跡DBを読み取り専用再読込、証跡digest前後同一3dae75f9497283e89afa2556bac03e71b1cba68a65663f439f4920245b791cac。旧境界モデル16参考→V1 12保留、正の両軸4保持。独立分数grid11,495軸組み合わせ：旧エンドポイント範囲内丸めゼロ288→保留、正常2,778維持、既存エンドポイント範囲外8,429保留維持、新採用0。半量子境界3軸条件。これはWorkStore実製品・CLR実行ではないし、全入力妥当性／ワークブックの本製品読込を保証しない。
- D独立固定V1審査：別Fraction/96-bitモデル19,440条件（商品・口座・経路×数量等）旧エンドポイント範囲内のゼロ312→保留、正4,504保全、既存保留14,624維持。うち両軸136・外貨のみ88・円貨のみ88。D source/fixture reviewも限定REVIEWED（D証跡 fx_product_alloc_probe.py 07fc843c / FX_PRODUCT_ALLOC.json 044dc3ed、統括で保存）。非ゼロの丸め、税務上の適合性、実際のWindows/CLR/Excel/顧客データ・外部受入は証明していない。

## 次工程
他担当のRestoreFxReview独立厳格化と呼び出し競合なし（別hunk）。統括で固定差分統合・独立審査・C#コンパイル及び実機試験の個別承認へ引渡す。本機能は通常実商品への正式税計算適用・正式配布・main統合を許可しない。本担当GitHub書込・PC起動・Runner/Actions・実利用者資料・課金・外部委任0。 
