# 追加コードレビューと連成保存再開の修正（2026-12-03）

対象はmain `961fa224c006b750650b22dbe5834afc94ac21e2`（PR #91統合後）。
GitHubの未解決issueはレビュー開始時に0件。今回は施工変位表示、工程の実行順序、
連成チェックポイントと時間履歴の読込を点検し、次の2件を修正した。
全コードに不具合がないことを保証する検査ではない。

## 再現した問題

1. **P2：時間連成・流体量履歴の読込エラーでファイルが開いたまま残る。**
   `FSReadCheckpoint`と`FSLedgerRead`には、一部の明示的な入力検査にしかCloseがなく、
   数値パーサーのエラー、予期しないEOF、ユーザー中断等が上位へ抜けた場合にハンドルが残った。
   上位の`GWReadCheckpoint`が閉じるのは自分のwater.csvであり、下位が開いた別ファイルは閉じられない。
   修正前の実Excelで9経路の`FreeFile`変化（1→2）を確認した。
   両読込へ共通のエラー後始末を追加し、自分が開いたファイルを閉じて元のエラー番号・説明・発生元を再送出する。
   正常Close後はf=0にし、後続の履歴読込でエラーになっても既に手放した番号を閉じない。
   エラー18は既存の中断フラグも設定する。データを読み飛ばして解析を続ける処理は追加していない。

2. **P2：時間履歴の空行・空の状態IDで保存再開全体が停止する。**
   `FSResultsResume`の`Split(id, "_")(0)`はidが空の場合に空配列を参照し、実行時エラー9となる。
   実際の連成計算後に時間履歴へ空行を挿入、または状態IDを消去した2例で再現した。
   接尾辞でも停止する既存のValを直接使用して配列参照を除き、状態IDのない行を再開履歴から除外する。
   正常なC/S状態ID、受理数、工程の実行順序による履歴整理は維持する。

## 最終ブックでの検証

- 全64登録VBA／112埋込モジュールを実Excelでコンパイルし、ソース一致を確認。
  前回ブックとの差は修正3モジュールとビルド表示の計4モジュールのみ。残る108埋込モジュールは一致する。
- 専用回帰：2読込×6条件＝12通り。正常、空ファイル、途中EOF、非数値、制御したエラー5／18。
  修正後は全12条件でFreeFileが読込前と一致し、中断18も伝播した。中断はテスト専用の故障注入であり、手動キー入力の試験ではない。
- 同じ仮定圧密柱で、通常／時間履歴に空行／状態ID消去の3種の保存再開がPASS。
  工程IDを10→70→20とし、数値IDの大小ではなく実行順序で再開することも確認した。
  各再開の結果節点表と、全積分点の水圧・sx/sy/txy/sz、反力、受理時刻・受理数を連続計算と照合した。
- 既存回帰47ケース：変形基礎17、施工18、静水圧K0・圧密12。最終版46例と旧版SRM比較用1例で、期待した入力拒否も含む。
- 施工変位UIの再読込・描画、元1m入力のP0初期化（24,568節点／12,117要素／49,136自由度）を確認。
- 元1mの物性・形状・載荷・支持等の入力、材料11・12のc=6,000kPa、数値定数・UDT、3DLLの同一性を監査。
  今回は保存再開と履歴整理の修正であり、1mの自重・全施工・フルSRMは再実行していない。
  前回PR #91の1m全工程の実績は、その当時のビルドの検証として保持する。

試験条件は仮定モデルであり、実測較正・大変形を追加したものではない。

## 配布と再検証

[保存再開修正版1m入力・3DLL・全ソース・試験・記録](../delivery/2DSoilFEM_resume_cleanup_20261203.zip?raw=true)。
従来の既定SRM入力（DEFORMATION_MODE=0、c=6,000kPa）を保持する。
このZIPは新しい解析結果ではなく、修正済み入力ブック。
前回配布の4例題はPR #91当時のブックであり、この追加修正を適用済みと扱わない。

ビルド：`20261203_REVIEW_RESUME_01`。
ブックSHA-256：`f6fa3e5a7c5f28bad79ec484fadd15e134e0f8487fa8cd5cc443da9044b60b63`。

記録：[修正前の再現](verification/review_resume_20261203/cleanup_before.json)、
[修正後の専用回帰](verification/review_resume_20261203/cleanup_after.json)、
[ビルド](verification/review_resume_20261203/build.json)、
[入力・定数・DLL監査](verification/review_resume_20261203/compatibility.json)、
[基礎17](verification/review_resume_20261203/core.json)、
[施工18](verification/review_resume_20261203/staging.json)、
[地下水12](verification/review_resume_20261203/wet_k0.json)、
[1m初期化](verification/review_resume_20261203/initialization.json)、
[UI](verification/review_resume_20261203/ui.json)。

```powershell
python tests/check_fixed_stress_resume_cleanup_excel.py --book <展開先>/修正版1m.xlsm --out <新規出力先>
python tests/check_resume_cleanup_delivery.py delivery/2DSoilFEM_resume_cleanup_20261203.zip
```

前者はデスクトップ版ExcelとVBAプロジェクトへの既存のアクセス環境を使用する。
後者は固定されたブック、全ソース、3DLL、限定した回帰記録のオフライン照合であり、解析の実行ではない。
