# 独立審査：株式分割・併合の原本口座別数量照合
固定親 a0eb28888872a4717c4d42f0775b1fb3d97471ab。旧 CorporateActionReview.cs 6acc5819a4be08ca0ff80a4db65cfdb7d651dd27、候補 90edd7fdc8e22d3022c7a12f9bdb6e8db48c2a9b、共通 NativeQuantityExact.cs 46f6216a75d4b6187b54908f81c7098037192097。提案 fixture CorporateExactAccountFixture.cs 43162bb7233d2bff247e1231163011225620c87b（静的確認のみ）。

LIMITED_REVIEWED。先行原本銘柄別期間照合を正確化しただけでは、口座間の微小な逆向き差を相殺できてしまう。候補は口座毎に買・売を別々に正確な整数格子で集計し、期首＋入−出＝期末を完全一致で確認する。両方向有なら従来の全数出庫・再入庫条件を厳格に保持し、正味増減だけの一致で偽の全数入出庫を認めない。比率の整数要件、方向、同日原本全行・重複・訂正・出典・通貨・金額空欄、他の重複取引の確認、SpecialCalculationによる比率・簿価確認を変更していない。新規承認や税の合格は付与しない。

独立 Fraction 721条件：6比率（2:1、1:2、3:2、2:3、5:2、2:5）、5量級（小数を含む）、行順2種、正しい単一／分割記載・逆方向口座差・正当な全数入出庫・同量epsilon追加による偽の全数入出庫・部分的混在・一方ゼロの対照。旧Decimal丸めモデルの誤一致184→0、正常361維持、既存HOLD176維持。67件の独立合成XLSXをメモリ生成し実ZIP/XMLの口座・数値文字列を再読取、全条件一致（候補C#を動かした証跡ではない）。corporate.py e96d3ceab36435fe91ed19bafb42b21c531182af、corporate.json 66de90161224fae2af3c14a72ebca5449b46e5db。

未実施：C#、ClosedXML、Windows、Excel、実顧客原本、税務・製品受入、実行ワークフロー、Runner。NativeCheckの手作りデータ真正性・他の TransferReview / BondPreparation / WorkStore 等の数量照合経路はこの修正範囲外。GitHub書込、PC、Runner、追加料金なし。
