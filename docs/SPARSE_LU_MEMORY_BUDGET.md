# 非対称SparseLUの作業領域予算（#113）

従来は入力CSRの見積りだけで分解を開始し、LU因子を含む上限判定を分解後に行っていました。128×128格子・7 MiBでは、解を棄却する前に1,221,240非零の因子を作っていました。

分解前に、入力・スケーリング・順序付け・固定作業領域とEigenの初期因子容量を検査します。さらに、4本の因子配列を確保・拡張する直前に、既存配列・新配列・退避コピーを合算して検査します。上限超過は専用例外で中断し、出力を変更せずrc=7を返します。確保失敗時の小容量再試行は、既に検査した最大容量以下です。数値的なピボット選択・スケーリング・反復改良・元の行列に対する残差判定は変更しません。

`SOLVER_MEMORY_LIMIT_MB` はMiB単位のソルバ作業領域予算です。VBA側の既存CSR記憶量を控除してDLLに渡します。Excel本体、ブック、表示、ランタイム、アロケータの管理領域を含む**プロセス全体のRSS上限ではありません**。設定画面とイベントにもこの範囲を明記します。既存のメモリ設定が旧「設定」シートだけにある場合は「高速化設定」へ追記し、既存値・数式・他項目の位置を維持します。

新しい任意エクスポート`sfslu_budget_diagnostics`がない旧DLLでは、一般SparseLUを呼ばず、従来の帯・GMRES経路へ戻ります。SPD・疎行列LMの互換性は維持します。

## 検証

| 合成ケース | 結果 |
|---|---|
| 16,384自由度・81,408非零、5/7 MiB | 分解前にrc=7。数値分解呼出し0、因子非零0、出力初期値54321を維持 |
| 同じ格子、64 MiB | 受理。元の行列に対する独立残差9.38×10⁻¹⁶、旧DLLとの解の差0 |
| 1,024自由度のランダム疎行列、7 MiB | 初期確保は通過し、拡張前に中断。承認済みピーク5,587,168 B、棄却した必要量8,124,608 B、出力不変 |
| 同じランダム行列、64 MiB | 受理。旧DLLとの解の差0 |
| 実Excel/VBA入口、7/64 MiBとOFF | 予算外・OFFは補正出力と材料受理回数を維持。64 MiBは独立残差を満足 |
| 旧DLL | 未対応を記録して従来経路へ復帰 |

実FEMの強い合成矩形で、新旧DLLの荷重計算・保存再開も比較します。実地盤の安全率をこの矩形から推定する試験ではありません。計算資源による棄却を物理的な破壊上限へ変換する変更はありません。

```powershell
native\build_sparse.cmd C:\path\to\eigen-3.4.0
python -B tests/check_sparse_lu_budget.py --dll native/bin/sparse/soilfem_sparse_x64.dll --legacy-dll C:/path/to/old.dll --out C:/path/to/new-native-evidence
python -B tests/check_sparse_lu_budget_excel.py --book C:/path/to/current.xlsm --out C:/path/to/new-excel-evidence
python -B tests/check_sparse_lu_budget_excel.py --book C:/path/to/current.xlsm --legacy-sparse-dll C:/path/to/old.dll --out C:/path/to/new-legacy-evidence
python -B tests/check_sparse_lu_budget_fem_excel.py --book C:/path/to/current.xlsm --legacy-sparse-dll C:/path/to/old.dll --out C:/path/to/new-fem-evidence
```

[合成ケースの実行記録](verification/sparse_lu_budget_20261212.json)を同梱します。

## Eigenの版とライセンス

`native/sparse_lu_budget_expand.h`はEigen 3.4.0の`SparseLU_Memory.h`から拡張関数を取り込み、確保前の予算検査を追加したMPL-2.0対象ファイルです。原著作権・SuperLU由来の通知・変更通知を保持し、[MPL-2.0全文](../native/COPYING.Eigen-MPL2)を同梱します。このファイルは他のApache-2.0ファイルとは別のライセンスです。Eigen 3.4.0、64 bitのEigen::Index、32 bitのStorageIndex、doubleにコンパイル時固定しています。Eigenの版やパネル・スーパーノードの既定容量を変更する場合、作業領域見積りと回帰を再検証してください。

診断配列8要素は、順に固定作業領域、初期必要量、承認済み最大量、棄却した必要量、事前検査通過、数値分解呼出し、確保検査回数、因子完成を表します。診断値は呼出しスレッドごとに保持し、各LU入口でリセットします。
