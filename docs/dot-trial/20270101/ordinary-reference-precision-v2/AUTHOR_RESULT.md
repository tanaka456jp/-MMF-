# 通常売買参考計算の明示数量・取得費消失対策 V2
固定基点: cumulative a0eb28888872a4717c4d42f0775b1fb3d97471ab (ReferenceCalculation.cs 56a0d99dffe106a9843019f835d5b70809bcb21d、Ledger.cs aee79d7d...、Scope.cs 9e7468a8...、NativeCalculation.cs 2a7a71c3...)。専用記録4f140563506e5240c5b4ac4afff61ee4d87ffd84。正式PR4/main未変更。

## 根本原因
既存Calculatorのdecimal加減はOverflowExceptionが発生しない場合も、96ビット係数・最大28桁を超える精度の下位桁を丸める。例えば1000 + 10^-28は1000として表現され、明示された数量/外貨簿価/円貨簿価の正値増分が消える。同じdecimalの口座合計と原本数量投影を比較しても、ともに丸められた値で偽一致する。正の比例売却簿価が0に丸められ、あるいは残数量ありにかかわらず全簿価を消費するケースもある。以上は式・有限有理数モデルからの特定で、C#実測ではない。

## 最終製品差分
ReferenceCalculation.cs d14f475db94f5c9f606f3675db33a00d3ae924d2 のみ変更。Ledger/Calculator、NativeCalculation、VBA法定/既存丸め、FX換算、特別取引、Migration、帳票は変更しない。
- 各口座・売買行の明示数量加減と、選択期間前の原本数量投影・期首口座合計・計算後合計をBigIntegerの正確な28位係数で検査。
- 期首＋明示取得費だけの簿価については個々の買付/累投金額の加算が厳密に保持されない場合HOLD。既存の比例売却による参考decimal近似がある残高は、数学的な加算がdecimalで表現可能なら正確一致を求める。表現不能時は独自のhalf-even方針を強制せず既存近似を維持するが、正の購入額が完全に消失する場合は拒否。
- 正の売却配賦が0になったり、簿価移動が全部消失、残数量があるのに取得費ゼロの場合はHOLD。部分売却の既存配賦・残額の近似、売却益・集計の参考丸めそのものは変更しない。全売却時は数量・簿価ゼロを確認。OverflowExceptionは明示InvalidDataExceptionへ変換。
- V1 dba1d9bf は正常なq7/y10などの比例売却から生じる非表現可能な厳密残額までHOLDした。独立指摘により不採用、V2では通常の比例配賦丸めを維持。
- この修正は参考計算経路のみ。原本の真偽、源泉資料、法定税務端数、配賦の精度全般、実際の累計利益の厳密値、他の特殊計算経路への波及を合格扱いしない。

## 実行した検証
verify_exact_reference.py blob5e72d4af875a92f4000c8a0c93f8222d48cff4f2 の有理数・96ビット係数モデル：明示正確額73、明示不表現39拒否（全消失35を含む）、モデルoverflow5、通常の部分売却2325維持、近似後購入8359維持／全消失1018拒否、極小配賦907拒否、口座合計偽一致15拒否／正値21。このカテゴリーは重複を含み、実CLR合計件数ではない。Pygments括弧の字句整合と対象実ソース条件確認PASS。独立BのV2モデルでも通常119部分売却と476配賦後買付を維持、V1正常HOLD39は解消、完全消失/overflow拒否。LIMITED_REVIEWED。
ExactOrdinaryReferenceFixture.cs b37312bc5942e538c55375a115f00bab39fdbec1：JPY・USD両口座、極小数量買/売、極小取得費/円価累投、部分売却の0配賦、普通分数3/7/30とその後の買・売、最大値境界、overflow、全売却、期首口座合計、前期間投影、公開NativeCalculation.Prepareを経由する通常原本の正常/極小金額を検査する prospective C# fixture。Program.hook.txt 3d0dc7575c8ab0016a78a9d3566262f0ddee1c31 の ExactOrdinaryReferenceFixture.Run(Check); を既存Programに他担当のhookを維持して追加すること。
実CLR/Windows/Excel/実原本・製品受入は NOT_RUN。GitHub書込み、PC、Runner、環境導入、料金、外部委任なし。
