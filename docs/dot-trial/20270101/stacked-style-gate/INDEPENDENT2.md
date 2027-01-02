# 帳票スタイル検査の独立限定審査

固定 review_stacked_amount.py 9731b99fd1a431f020a8b026d4536cedf416ab23、test_review_stacked_amount.py d5b21ab7a22e1ca6dce62ad5a2482f7552412725. コードを変更せず、別場所で試験した。正確な金額literalとLF/CRLF、円貨の11pt太字、外貨の8pt非太字、右・縦中央・折返し・非縮小の出力マーカーを診断する限定検査として LIMITED_REVIEWED。

既存3/3。独立style_probe.pyで実openpyxl XLSX保存→再読込を用いた1440条件（円のみ/外貨、円fontサイズ10/11/12,bold true/false/未指定、外貨7/8/9,bold true/false/未指定、縦top/center、wrap、shrink、横left/right）。3正常、1437不一致が全期待一致。実装の目的であるmarker契約は確認した。

追加の範囲反証：上付き・取消線・白文字を含む実合成XLSX（他の検査対象markerは正しい）も各1ファイル、この限定検査は通過した。したがって物理的な見え方、全font properties、帳票のユーザー視認性（文字切れ・隠れ・全書式・Excel印刷領域）が合格したとは扱えない。製品writerがこれらを出力するという意味ではない。Windows Excel、印刷、PDF、実顧客、CLR/ClosedXMLは未試験。追加課金・Runner起動なし。
