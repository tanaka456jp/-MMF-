# 期首／移管確認表の保存時の上書き・消失防止（限定候補）
基準: 5e5bef1937e0bfbd839116b5787be0f9481d1d06。既存の AcceptanceReadiness.PublishLocal (f1aca33b) と同じ公開処理を2つの確認表にも適用する。元の実装は最終出力先を直接開き、書込例外後にその名前を削除していたため、失敗時の不完全ファイル露出と、別の正当な保存処理が作成したファイルの消失を防げなかった。新規作成のステージを同じディレクトリに置き、書込完了後に置換禁止で公開する。既存対象パスを削除しない。入力・様式・計算・原本参照・明示的な確認条件は変更しない。
- 変更: AcceptanceReadiness.cs 27e53b7f5454ad380fe46bad542e01e86ecae5c1（既存ヘルパーのinternal化のみ）、OpeningEvidenceSheet.cs b0a7234022727e4b5c0f98bf6c90bf9da7fe3217、TransferEvidenceSheet.cs 06688c2b1deee9901ea6e4b172ea4408772a939a。
- Linux実合成XLSXとPOSIXファイル操作: 通常8、既存衝突8、後発衝突8、コピー異常8、異常時別ファイル保全8、旧方式の消失8を確認。os.linkは.NET Move(false)の置換禁止のモデルであってCLR実行ではない。内容をopenpyxlで再読取。
- C#の追加8判定は現時点NOT_RUN。Windows/NTFS/ClosedXML、本番原本、物理的証跡保全未確認。ステージ名を含む外部書込み、強制終了残存、ファイルシステムの正式受入は別検証。顧客データなし、Runner/Actions/費用なし。
独立C：元3 blobの直接SHA照合と逆差分全バイト一致。独立実合成XLSX/POSIX20条件（通常・既存種類・後発衝突・書込異常・他ファイル保全・同時2writer・ステージ名衝突等）限定REVIEWED。旧37バイト部分露出／別ファイル消失を確認、新モデルで保全。C# Reflection/CopyToの静的設計確認のみ、ネイティブ試験は未実施。
