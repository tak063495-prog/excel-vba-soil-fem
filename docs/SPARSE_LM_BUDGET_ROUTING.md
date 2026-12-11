# 疎行列LMを帯容量の検査前に試す（#122）

`P6SolveResidualRecovery` は、CSRがあっても帯行列の作業容量やLong添字の条件を先に検査していたため、疎行列LMが予算内で解ける問題まで棄却していました。

疎行列だけの試行を分離し、帯配列を作らずに入口から呼びます。成功しなければ従来の帯・VBA経路へ戻り、その時点で帯容量と添字を検査します。疎行列を再度呼び出すことはありません。DLLに渡す予算から、既存CSRと別途組み立てた材料残差Jacobianの記憶量も控除します。DLL内の予算判定・元の正規方程式残差検査は維持します。

実Excelで入口から次の合成CSRを確認しました。使用した16,384自由度・81,280非零の格子では、帯作業量と既存CSRの合計は約66.30 MiBです。

| 条件 | 結果 |
|---|---|
| 64 MiB、疎LM ON | 疎行列で受理。独立に求めた正規方程式残差は約9×10⁻¹⁵ |
| 128 MiB、疎LM ON | 同じ疎行列補正と一致 |
| 1 MiB | 棄却。補正出力の初期値を維持 |
| 64 MiB、OFF | 帯容量で棄却。補正出力の初期値を維持 |
| 128 MiB、OFF | 従来の帯補正が受理され、疎行列補正と一致 |
| 65,536自由度、帯の平坦添字がLong上限超過 | 256 MiBの疎行列経路で受理 |
| 疎LMエクスポートのない旧DLL | 帯予算外なら棄却、予算内なら従来の帯経路へ復帰 |

全ケースで行列・右辺と受理増分数を検査します。失敗を安全率の破壊上限として使用する変更はありません。これは経路選択の修正であり、一般SparseLUの分解中のメモリ管理を扱う#113とは別です。

```powershell
python -B tests/check_sparse_lm_routing_excel.py --book C:/path/to/current.xlsm --out C:/path/to/new-evidence
python -B tests/check_sparse_lm_routing_excel.py --book C:/path/to/current.xlsm --out C:/path/to/new-legacy-evidence --legacy-sparse-dll C:/path/to/old/soilfem_sparse_x64.dll
```

[合成ケースの実行記録](verification/sparse_lm_routing_20261212.json)を同梱しています。
