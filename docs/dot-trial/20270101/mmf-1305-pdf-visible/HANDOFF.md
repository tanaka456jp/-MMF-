# MMF Excel合成PDF証跡の不可視トークン拒否（2027-01-01 13:05 JST枠）

## 固定基準
- tanaka456jp/-MMF-, detached product **5e5bef1937e0bfbd839116b5787be0f9481d1d06**。GitHubから直接固定 desktop/parity/check_pdf.py a7826cd084a5394fcb8284597bb01ca73c51347d、test_check_pdf.py 17adf4c5b82fcdc0832c4785c30d111b8ec5b818、print_evidence_tokens.py 63879170aca8821a12d4cfbe5b817b9977c0b739、Export-SyntheticPdf.ps1 8176249092e59fb7e84a94f03ea8f973fb0f423f を取得・byte hash一致確認。
- 旧gateはページ縦A4と抽出した文字列/値を照合し、rendered PNGのsize>0を検査するだけ。実PyMuPDF生成PDFでは最終ページのrendering mode3、opacity0、白地白文字、後から白の不透明描画で隠した全トークンが get_text に残り、完全白色PNGだが旧PASS。単一金額だけ隠す場合も旧PASS。この反例は実顧客資料や現行Excel出力の誤りを意味しない。

## 修正・固定候補
- check_pdf.py **828fe97313fac742713436003317d4e817d00f41**、test_check_pdf.py **c22064da318af894cf30cd269495ed6841748ba4**。元の数値token照合（print_evidence_tokens.py共通）は全バイト不変、PDF出力/Windowsスクリプト/Workflow/XPS/Excel writer/計算本体は未変更。
- 元の全ページ抽出構造・既存出力先保護は維持。既存1.5倍RGB証跡rasterを保存前に用い、rawdictの同一抽出行にあるfixture tokenの各非空白文字に対し、同一Unicode+同一originの実painted texttrace (type0/1, opacity>0) と一致すること、bbox内がページ領域であり同じrasterのいずれかchannelに>=8階調コントラストが存在することを要求。NFKCが単文字⇔全体で一致しない場合は推定しない。数字/識別子matchは元NUMBER/_decimal_token/境界を使用。元の正当な抽出行を単位とし、近接の正当別glyph spanは許容するが跨行や任意のtrace結合はしない。V1単span限定は正当分割の逆例で不採用。
- 元証跡の原子的公開の順序、既存遅延render/link失敗処理、出力衝突・既存証跡無上書きを維持。新ゲートはtemp raster検証後、全pageが合格するまで公開/PASS印を出さない。

## 実行結果
- actual PyMuPDF 1.26.6、既存C#非依存Linux fixture11/11 PASS（旧9メソッド＋追加2メソッドで新9不正/7正常subcases）。
- 旧a7826cd0対新828fe973 actual differential：6ページ合成PDF16本、旧16/16 PASS、新不可視9/9拒否（出力/PASS印0）、正常7/7保持。不可視：ignore、opacity0、白文字、白overpaint、単一ignore、単一白、途中のsplit非表示、最後の字のみcover、低contrast。正常：黒地白字、正当split、stroke、fill+stroke、桁区切り/符号、実page rotation90/180。別の初回再現7PDFの旧PASS全件、うち実白画面4件。生成したPDFはすべて架空トークンのみ。
- reproduce.py b9c0aae9fa41f0c836235cd2f46babdb6229763e / BASELINE.json cb4ff67e8cf7492aae96ded273d159b51908dd53。
- compare.py 4055c4c8585e3f12a0d1df41df6036074c2605b3 / COMPARE.json e90d21d808751f04997d5e57cf015554e862ee47 / RESULT.log 7e2676d49e91861e3fb36e63a8213bed03151ed1。
- 固定V2を独立担当へ引渡し済。審査結果は統括側で記録。

## 限定
OCR/文字輪郭/実際のExcel表示品質・可読性・真正性・用紙配分・税計算の完全性を証明しない。文字bbox内の別の罫線/模様がコントラストを供給する反例、任意PDFの複合transparency/clipping/同一位置別描画、font map異常や対象外unicode混在、全字形完全性は未証明。固定の既知synthetic fixtureに対する実ラスタ+painted charの限定防御。実Windows/Excel/CLR/物理印刷・実顧客資料はNOT_RUN、正式配布HOLDを維持。GitHub書込み/PC/Runner/Actions/外部委任/費用なし。
