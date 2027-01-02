# 債券手動確認・選択銘柄の正規化名称の不一致保留（限定V1、2027-01-02）

固定親：専用5afe8d2149d77ed4f83fabe62952ede49eb1eaf2／正式累積818c89be8340c867a910abc87974d728db703c83。既存の株式債券部分売却ゼロ配分、移管証跡、実機承認条件は変更しない。

## 根本原因
原本Excelの銘柄一覧「銘柄名（最終確認名）」、統合取引「銘柄名」、残高明細「銘柄名」は、個別コードで同じ銘柄を特定する正規化済みの情報。残高の「原本銘柄名」は原本表記として別の任意欄。NativeLedger.Read/Reconcileは取込件数・受渡日・銘柄コード・各基準日の数量を検査するが、対応する名称の矛盾まで照合していない。BondPreparationは原本の対象コード・取引件数、対応通貨、非MMFなどを確認する一方で、対象取引／残高の異なる正規化名称を銘柄一覧名称に読み替えて、違う債券の確認済み取得費として参考計算できてしまう。同じ数量・コード・金額では別名称の同一性を証明できない。

## 実装
BondPreparationのPrepare（正式累積ではPrepareCore/Rebuild）で対象銘柄一覧の名称が有効な文字列であること、対象コードの全統合取引及び**実際に存在する**対象残高行について正規化名称が銘柄一覧とStringComparison.Ordinalで完全一致することを要求する。欠落・矛盾時は原本の銘柄コード・名称変更を確認する旨で保留（InvalidDataException）。一致していない別名・大文字小文字・全角半角・シリーズ差などを推定で統合しない。原本任意欄の歴史名称は同じでなくてもよい。別銘柄の名称は対象銘柄に帰属させない。既存NativeLedgerの両端ゼロ・残高行省略規則、原本の受渡日・数量・口座・件数、手動確認金額・実支払額・報告・既存MMF排除・特殊取引拒否を変更しない。実際の名称変更は原本で同一性を確認する別工程。Verify及び既存保存済み参考計算の再構築も同じ照合を通る。旧保存内容に矛盾がある場合は読み替えも保存上書きもせず原本確認待ちとなる。商品の法的判定・通貨・数量単位や利払／費用処理等の包括証明ではない。

## 固定候補
|ファイル|専用|正式累積|
|--|--|--|
|desktop/Mmf.Core/BondPreparation.cs 原|6c1793374c4f11681223ceded28808f3f89c0c3a|36c461eacb311ccf1b1d814ed8af022bdf07e9|
|同V1|2eea3a27b69dda071405d88c58d2535281b17a10|bd96dab25d129c6848022c76e1467a896742841b|
|desktop/Mmf.Tests/Program.cs 原|6e1e97eb6e3331831035f24d89e677c4b4d4f352|8ea36bdfa3a099e5a44948f67331a97f671fd877|
|同V1（既存bondPreview直後に独立hook）|0a333f8678cef5bd602ca88bfb9d87f0c3488682|fcf716a96f5efec571c86a1e675e42b33acf674d|

新desktop/Mmf.Tests/BondNativeNameBindingFixture.cs **ac7745bf4ea72e5e07587c46b7f2d26acdfc2215**（両同一）。パッチ専用ff7515a7abf0f7d910f9050eccb9a93608b617bf／正式累積8d381682834dff5bd28ce926ffc656a8c8c5216a。他担当のProgramフックは別hunkで統合。既存正常BondReceiptFixture/BondCorrectionFixtureの同一名称を目視照合。全既存の正常挙動を実行試験で認定したわけではない。

## 合成証跡
- 共通C# fixture：一般・特定の2口座×対象銘柄一覧1・統合取引購入/償還2・残高期首/期末2・6不一致名称＝60合成例の実XLSX SaveAs/reopen→NativeLedger.Read（数量照合）→BondPreparation.Prepare／元参考計算のBondSource置換Verifyに個別保留期待。正常対照として別銘柄名の不一致、原本歴史表記、前後空白の既存正規化、ゼロ残高行省略、全正規化名称一致の変更、別途確認済み取得費980対原本985、各口座数量と出典の保存を確認するコード。直組み保存データの欄欠落も拒否。**CLR・C# fixtureは全件NOT_RUN**（dotnet/csc/monoなし）。
- 実行済み独立Python：bond_name_binding_probe.py d6be803445bf5d749fb3a06550002912aeec69c5、BOND_NAME_MODEL.json 573816a4e9b21b5d0b564d5023fc85ac4c33ce9e。架空の実4シートXLSX88ファイルを生成・物理再読取、ZIP XML確認、コード/件数/数量/日付/独立残高照合を分数と文字列でモデル化。原本の文字列と各証跡・取得費確認入力を独立保存。旧の数量照合済み62不一致参照→HOLD、正常14旧新同一、既存不正12保留維持、新採用0、元XLSX変更0。これは該当source guardモデルに限定、公式NativeLedger/C#実行や税額計算の合格ではない。
- D独立17物理合成XLSXの別モデル：旧6名称不一致通過→HOLD、正常7保全、既存拒否4保全、NFC/NFDと大文字小文字等も範囲。D証跡 bond_identity_probe.py39615782／BOND_IDENTITY.json1af4cd18、独立審査結果は統括で固定ソースと照合する。

全Windows/CLR/Excel実機・実原本・税務申告・正式納品はNOT_RUN/HOLD。子担当GH書込・PC/Runner/Actions・課金・外部委任・顧客情報利用0。 
