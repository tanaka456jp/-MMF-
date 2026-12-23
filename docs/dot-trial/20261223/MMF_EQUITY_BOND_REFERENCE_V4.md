# 外国株式・外国債券の取得費参考計算 第1段階（2026-12-23）

固定製品基準: 7e155ab99854afb0369d2f40856202f73f0f0a80。
既存独立試験 [Run 51106390389](https://github.com/tanaka456jp/-MMF-/actions/runs/51106390389) は4/4ジョブ合格。隔離SHA 710b351d15947ad14f2fcf01b5e04a837e0b8927 は固定製品との差分が試験Workflowだけであり、今回の新候補の合格ではない。重複起動なし。

## 実装範囲
- 従来 NativeCalculation.ConvertSecurity, TransferBalanceEvidence, ManualTransferDraft, AnnualContinuation にあるMMF限定経路を保護。既存MMF/円建動作・正式申告用の判定を変更しない。
- 既存保存済み外貨移管を固定headから取得し、通常売買なしの移管期間と、同一基準日・同一原本観測行から始まる通常売買のみの翌期間を参考として接続。外株は株数/1株価格、外債は通貨額面/額面100当たり価格。手数料・税・経過利子なしで両通貨実額の証拠がある限定経路で、数量・外貨簿価・円簿価の各口座の変動を照合し、移管時価・為替の置換は禁止。価格×数量を原価推定に使わない。
- 原本数量表記、通貨・商品、名義・機関、原本銘柄名、期間と各資料の照合を要求。価格・数量原文の丸めによる偽一致を拒否。複数移管からの参考計算、別期間の特定買付/一般部分売却、株の実再投資、年境界をまたぐ試作回帰を追加。保存済み訂正・取消の既知headを再確認。株債券の新経路はまだ製品画面、永続化された年次計算結果及び申告用計算へ接続しない。
- 既存通常参考計算の画面・明細・一覧・Excel/PDF用共通ReportBookで、口座別の参考円貨単価、原本出典と原本行、基準数量と商品別規則を区別。帳票明細の長い金額・出典は推計高で最大5行まで可変改ページ、過大な行は切り詰めず保留。これは新しい株債券経路の帳票接続ではない。

## 独立審査
指定モデル: ドッツ内部 GPT-6.2 Astra / Ultra、A実装・B画面帳票・D独立審査の3体。実backend・共通利用枠への影響は未確認。Work/Codex外部委任・追加課金なし。Cloud executor capability照会不全により、以下は固定ソースの静的確認と独立JS有理数/判定モデルであり、C#製品実行ではない。
- A V4: 原本金額35正常/84拒否、原本数量84正常/630拒否、独立216シナリオ・1,656口座残高照合・360移管3軸保存照合。V1の原本単位不一致、V2の別名義/銘柄等の確認票、V3の.NET Decimal丸め境界をDが発見、V4で修正し限定REVIEWED。作者の別模型750件は独立数と合算しない。
- B V2: 独立合成576条件（360正常、216過大HOLD）、4,905行・2,757ページの順序・欠落なし、推計最大690pt。初版で237条件850pt超を発見し、基準を緩めず可変改ページ。作者別模型192計算/40表示バインド、198レイアウト、12経路確認。限定REVIEWED。別増分として、既存内部移管帳票の7箇所・18個の画面用リテラルの改行を修正。原本出典文字列は加工せず、独立Dの短い2頁・長い3頁模型でページ境界を確認。既存計算不変、C#未実施。
- C# compile/test, actual Windows, WPF 150%, Excel/PDF render, actual customer, tax filing = NOT_RUN/HOLD。既存4ジョブの成功を新成果に流用しない。

参考一次資料（参照は税務合格ではない）: [国税庁 措法37の10・37の11共通](https://www.nta.go.jp/law/tsutatsu/kobetsu/shotoku/sochiho/020624/sanrin/1273/37_10-11/01.htm)、[No.1466 株式等の取得価額](https://www.nta.go.jp/taxes/shiraberu/taxanswer/shotoku/1466.htm)、[No.1478 国外転出時課税](https://www.nta.go.jp/taxes/shiraberu/taxanswer/shotoku/1478.htm)。既発利付債券の売買価額に含まれる経過利子相当額の区分や商品別税務丸め、国外転出帰国時の税務判断は未実装。単純にすべての経過利子を除外しない。

## 残工程
1. 同一期間の売買・移管が混在するイベントの根拠と順序、追加買付・各基準日の独立三軸、訂正取消後再計算。
2. 商品別の年間保存・復元、年次繰越、手数料/経過利子/償還等の根拠確認。既存計算・証跡の安全条件を維持。
3. 新型参考結果をUI・一覧・Excel/PDFに接続。通常参考結果と税務計算を分離、実機と独立実務受入を固定SHAで行う。
4. main統合、正式納品、顧客原本/実取引、無断Runner起動・Workflow変更はなし。

## Fixed candidate blobs
- desktop/Mmf.Core/ManualFxReferenceReplay.cs: aa1442e04d4a5da6bab6e4e5c0173f766290a9ae → ee56812aa0474177fee1870bb063d0ada71a9067 (14897 bytes)
- desktop/Mmf.Core/FxProductPeriodReplay.cs: NEW → 3e2af85548f67141124ae82b78b31744b4fb6ca9 (15745 bytes)
- desktop/Mmf.Tests/FxProductPeriodTests.cs: NEW → 44dfb980bfc38c07dab2952ecb92b46984ec281f (10846 bytes)
- desktop/Mmf.Tests/ManualFxReferenceReplayTests.cs: dedddf35bd677f9a424c1a160232799fab776a37 → aadafb25f0b4d3100f7288dd0b114f018bde484c (10122 bytes)
- desktop/Mmf.App/Program.cs: 85baa174de811168be217ac04229ffa22ff99f3e → 1251b652b8577d5c8c0e0b870f59ba0d70e2318a (234039 bytes)
- desktop/Mmf.Core/ReferenceReports.cs: 870e3a3f3e19beab49e5606bf3ce90897a63de0a → fe86a26b58b1a2e71e4987d9a345b8505caff445 (30046 bytes)
- desktop/Mmf.App/CurrencyDetailSmoke.cs: 5a7f86d5141f15d293d29a812d1ff1eb4c57128c → 4ca46188622f1ca2f15d4ef818df96595b00b735 (3120 bytes)
- desktop/Mmf.Tests/Program.cs: 85009527e230bf4ae3247c1f3f2eaf972c6eb5dd → d635dbcb2ddcf66a3b41fa31acba38aa61f928e0 (220839 bytes)

## Reproduction
`node docs/dot-trial/20261223/RUN_INDEPENDENT_MODELS.cjs .` from the candidate checkout verifies pinned model-source blobs and runs the independent models. The parent reran the four model bodies in V8 and observed matching counts; Node/C# executable entry points not run in this environment. This is not actual tax acceptance.
