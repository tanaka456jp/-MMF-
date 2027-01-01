# 2027-01-01 13:05 JST MMF 一般口座取得単価の選択案内

基準固定5e5bef1937e0bfbd839116b5787be0f9481d1d06。取得したApp/Program.cs a03e84900db3dcb9ae8e464cc5f534cb4f316622、Core/CustomerGeneralUnits.cs 7a03c6769d01620bee31fdfa5c25c6eecfec2580。Git blob一致。

問題：旧CustomerUnitsScreenは選択有無のみで取得単価照合ボタンを有効化する。表示中に準備未完了、基準日不明、同じ銘柄キー／非空銘柄コード複数、選択101件以上を選ぶと、ボタンを押した後で既存WorkStoreが拒否する。選択変更直後は理由表示が空欄。確認欄も照合前に押せる（旧版でも出力自体は不可）。銘柄コードが候補一覧から抜け、状態が右端で識別しにくい。

修正：候補の先頭に銘柄・コード・状態を表示し、現在選択中の基準日、件数、同一キー・非空同一コード、準備状態の問題を表示。見えている履歴の選択が条件を満たす場合のみ既存照合ボタンを有効化する。チェック欄は実際の既存照合結果が返ってから有効化。まとめ選択は既存の全置換であり、その注意文を明示。案内と注意文の最大幅を候補グリッドの既存MaxWidthへbind、折返し。現在選択の解除・保存履歴の再表示で再開可能。確認済みは申告用ではない。既存WorkStoreの独立再読込み、選択、計算、原本確認、報告、保存、押下後の検証・出力条件は不変。DBからの行が変更済みの場合の再検証は既存のWorkStoreが行う。利用者・基準日・選択の変更で確認と照合結果が取り消される既存処理も維持。

製品:
- desktop/Mmf.App/Program.cs 02e3c9bfcd58cd669e6e066fc70960de614ec8e6
- desktop/Mmf.App/CustomerUnitSelectionGuide.cs 70dc5daa35ceadd5b13a9fcc5cf8c6f028a39dcb
- desktop/Mmf.App/CustomerUnitSelectionGuideSmoke.cs 7d7ce1746c8cae37b6ab62514a0f5b8a10437892 (既存--smoke経路から1回、18合成条件・実画面未照合チェック無効、列順とコンパクト幅の測定予定)
- tests/test_customer_unit_selection_guide.py 406105d63e62818da970526e8c5154af4762bbbc (実Linux source契約+独立Pythonモデル)

Linux実行：実データなし。表示候補の基準日絞り込み及び別々の保存行選択を模した到達可能1032条件：旧950条件では押下可能だが既存コアが拒否、修正案0、正当80保持。防御的広域26208条件：旧8655誤有効→0、正当79保持。境界5（100/101含む）、複合解消2、状態遷移16。新未準備理由の全件併記。元コードに対する対象2ブロック以外完全一致、既存再読込及びreport block完全一致、core固定不変更。試験はpyモデルであり、実CLR/WPF/SQLite/Windows/Excel/PDF/顧客データ・実機・正式税務はNOT_RUN/HOLD。ユーザーの1366×768 150%実画面は未実施で、prospective smokeは論理viewportだけを測る。固定候補の独立審査は親が実施、自己審査を独立審査と扱わない。GitHub書込み、PC、Runner、Actions、外部委任、追加費用操作なし。
