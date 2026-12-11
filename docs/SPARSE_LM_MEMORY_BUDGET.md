# 疎行列LMの因子確保前の予算検査（#137）

一般SparseLUの#113とは別に、`sfslu_regularized_csr`のLDLT経路は、L因子を含む予算超過を数値分解後に判定していました。

入力と正規行列構築の保守的作業領域を先に検査し、正規行列ができた後もAMD順序付け・記号解析・数値作業ベクトルの記憶量を予約します。記号解析で求めたLの正確な非零数を使い、**L配列の確保前**に予算を検査します。従来の因子込み事後見積りもこの段階で照合し、数値分解後に初めて資源超過と判定することを防ぎます。記号解析と数値分解を分離し、数値演算は従来のEigen LDLTを使います。

VBA側は常駐CSR・追加Jacobianの記憶量を引いた予算を渡します。新しい任意エクスポート`sfslm_budget_diagnostics`がない旧DLLでは疎LMを呼ばず、既存の帯/VBA経路へ戻ります。既存の一般SparseLUガード、SPD経路、原CSRから求める正規方程式残差判定は維持します。

予算はソルバ作業配列を対象にした保守的な記憶量です。Excel本体・ブック・表示、ランタイム、アロケータ管理領域を含むプロセス全体のRSS上限ではありません。設定・イベントにも対象範囲を表示します。

## Windows DLLと実Excel

160×160格子（25,600自由度・127,360非零）を使用し、常駐CSR 2,754,052 Bを設定値から控除しました。対角5、北−0.7・西−0.9・東−1.1・南−1.3、右辺1+(i mod 19)/19、λ=1e-8です。

| 設定 | 結果 |
|---|---|
| 25 / 28 MiB | 正規行列の構築前に拒否。記号・数値分解0、補正初期値を維持 |
| 64 MiB | 記号解析でLの1,899,162非零を検出。必要量68,195,024 Bを確保前に拒否し、数値分解0 |
| 80 MiB | 受理。原CSRから独立に求めた正規方程式残差は約8.7e-15。旧DLLとの解の差0 |
| 128 MiB、疎LM OFF | 既存帯経路で受理し、疎行列補正と一致 |
| ガードのない旧DLL | 28 MiBは無変更で拒否、128 MiBは従来帯経路へ復帰 |

実Excelでは`P6SolveResidualRecovery`入口から同じケースを実行し、行列・右辺・受理材料増分数・補正出力を検査します。従来の「帯予算外でも疎LMなら解ける」64 MiBケースと、帯添字がLongを超えるケースも維持します。資源不足を物理的な破壊上限にする変更はありません。

```powershell
native\build_sparse.cmd C:\path\to\eigen-3.4.0
python -B tests/check_sparse_lm_budget.py --dll native/bin/sparse/soilfem_sparse_x64.dll --legacy-dll C:/path/to/old.dll --out C:/path/to/new-native-evidence
python -B tests/check_sparse_lm_budget_excel.py --book C:/path/to/current.xlsm --out C:/path/to/new-excel-evidence
python -B tests/check_sparse_lm_budget_excel.py --book C:/path/to/current.xlsm --legacy-sparse-dll C:/path/to/old.dll --out C:/path/to/new-legacy-evidence
```

[合成ケースの実行記録](verification/sparse_lm_budget_20261212.json)を同梱します。`native/sparse_lm_budget_symbolic.h`はEigen 3.4.0の記号解析から調整したMPL-2.0ファイルで、原通知・変更通知と[ライセンス全文](../native/COPYING.Eigen-MPL2)を保持しています。独自のAMD型で特殊化を分離し、他のEigen利用箇所へ影響させません。Eigenの版を変える場合は記憶量と回帰を再検証してください。

診断8要素は、正規行列構築の予約量、記号解析の予約量、承認済み最大量、棄却必要量、記号解析呼出し、数値分解呼出し、記号解析したL非零数、因子完成を表します。
