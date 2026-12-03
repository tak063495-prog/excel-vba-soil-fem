# Issue #93と配布検査の追加レビュー（2026-12-03）

対象はmain `a5a1a585755660cbab6daa1cbbdbbc4ee9ddb5f4`（PR #92）。
[Issue #93](https://github.com/tak063495-prog/excel-vba-soil-fem/issues/93)を実際の配布ZIPと検査全体で再現し、関連する完全性検査も確認した。
修正範囲はPythonの配布検査・回帰ツール。VBA・XLSM・DLL・解析条件・収束判定は変更しない。

## 確認した不具合と修正

1. **#93：カタログの重複で修正ソース欠落を見逃す。**
   64行という件数と、列挙されたファイルだけの比較では、`FEMFixedStressResults.bas`の登録を
   既存`FEMFixedStress.bas`の登録で置き換え、前者を削除しても検査を通った。
   実ZIPの内部チェックサムを更新し、旧チェッカーの全体実行が成功することを確認した。
2. **関連P3：一意な未登録モジュールへの置換でも欠落を見逃す。**
   重複だけの拒否では、元ブックに埋め込まれた別のSheetクラスへ登録を置き換えるケースを拒否できない。
   61／64モジュール用の従来の配布検査でも再現した。
   モジュール名・ファイル名の重複を明示的に拒否し、アーカイブ外に固定した登録内容の指紋と照合する。
   `src/vba/`の実ファイル集合も登録集合と一致させ、余分なソースと欠落を拒否する。
   登録の順序やJSONの整形には依存しない。既存の標準モジュールのtype省略は1として扱う。
3. **関連P3：検証ケースの件数だけでは、同じ例の複製を見逃す。**
   基礎・施工・地下水の各記録を同じ成功例で埋めても、件数だけを保つと旧検査は通った。
   期待する全ケースIDとの集合一致と一意性を確認し、入力拒否の例にはINPUT_ERRORを要求する。

## 回帰と検証範囲

実際のZIPを複製・改変し、各変種の内部チェックサムを再生成して旧／新チェッカーを別プロセスで実行した。
正常な基準ZIP、登録順序変更、標準type明記、旧64版、旧61版の**5条件を受理**。
カタログ重複・一意置換・type変更・余分なソース・欠落・検証例複製・入力拒否の偽装等の**13条件を拒否**した。
このうち12条件は旧検査を通過したもの、1条件は既存の拒否動作の対照である。

[18条件の旧／新比較記録](verification/issue93_20261203/security.json)／
[配布元と変更しないファイルの指紋](verification/issue93_20261203/provenance.json)。

**今回、Excel解析・1mフルSRMを再実行していない。**
配布中の入力ブックはPR #92のものとバイト単位で一致する。
材料11・12のc=6,000kPa、元の解析条件・収束判定、3DLLはそのまま。
従来47ケース・読込12条件・再開3条件の実行記録も書き換えずに保持し、今回の新たな解析実績とは扱わない。

## 配布・使い方

[入力Excel・更新した配布検査・ソース・検証記録](../delivery/2DSoilFEM_delivery_audit_issue93_20261203.zip?raw=true)。
VBAビルドは`20261203_REVIEW_RESUME_01`のまま。
XLSMのSHA-256は`f6fa3e5a7c5f28bad79ec484fadd15e134e0f8487fa8cd5cc443da9044b60b63`。
元の配布ZIPは履歴として保持し、今回の検査ツールの修正を適用済みとは扱わない。

```powershell
python tests/check_resume_cleanup_delivery.py delivery/2DSoilFEM_delivery_audit_issue93_20261203.zip
python tests/check_issue93_delivery_security.py --archive delivery/2DSoilFEM_delivery_audit_issue93_20261203.zip --out <新規出力先>
```

後者は最新配布だけを指定すると14条件を検証する。18条件の再現では`--legacy64`と`--legacy61`に
それぞれ`2DSoilFEM_deformation_review_20261203.zip`と`2DSoilFEM_deformation_priorities_20261202.zip`を指定する。
旧検査との比較にはPR #92当時の検査スクリプトを`--old-checker`／`--old-legacy-checker`で指定できる。
これらはオフラインの配布物検査であり、ソルバの再実行や実測較正ではない。
