# 引張頂点の反復補正に使う任意の高速化

どちらも既定値は `0` です。材料強度、流れ則、塑性接線、荷重、非線形の釣合い判定は変更しません。高速化だけから安全率やすべり面が確定したとは判断せず、解析ごとに全荷重時の釣合いと降伏条件を確認します。

## `APEX_ELASTIC_CACHE=1`

頂点のNewton補正に加える一定の弾性行列だけを保持します。毎回の塑性接線の組立ては従来どおりです。従来と同じ積和順序で弾性行列を加算します。

固定形状・SOIL要素で、GRAVITY/APPLY/LOAD/SRM/WATERだけからなる解析計画を対象とします。応力依存弾性、連成・混合u-pは対象外です。形状世代、要素の弾性係数または厚さが変わると再構築します。使用量は `SOLVER_MEMORY_LIMIT_MB` の1/4、かつ128 MiB以下とし、上限や割当てエラーでは従来計算へ戻ります。

## `NATIVE_SPARSE_LM=1`

従来の列スケール付き補正方程式 `(BᵀB + λI)y = Bᵀf` を、帯行列Choleskyの代わりにEigenの疎行列LDLTで解きます。固定自由度、列スケール、λは同じです。元の非対称接線を対称化する処理ではありません。正規方程式は従来から残差回復に使われているものです。

元のCSRから正規方程式残差を再計算し、従来の許容値を満たした補正だけを返します。旧DLLで追加エクスポートがない場合、メモリ上限、非有限値、分解・残差検査の失敗では従来処理へ戻ります。失敗時に出力補正を変更しません。既存のDLL ABIとエクスポートは維持します。

MSVC x64とEigen 3.4.0で `native/build_sparse.cmd C:\path\to\eigen-3.4.0` を実行し、生成される `native/bin/sparse/soilfem_sparse_x64.dll` をブックと同じフォルダに置きます。従来の `soilfem_native_x64.dll` は引き続き必要です。変更したVBAモジュールを取り込んでコンパイルしてください。

## 検証

公開用の人工データによる結果を `docs/verification/apex_recovery_acceleration_20261211.json` に記録しています。

```powershell
python tests/check_sparse_lm_numeric.py --dll C:/test/soilfem_sparse_x64.dll --out C:/test/lm_numeric.json
python tests/check_apex_elastic_cache_excel.py --book C:/test/model.xlsm --out C:/test/cache_q8 --element-type Q8
python tests/check_apex_elastic_cache_excel.py --book C:/test/model.xlsm --out C:/test/cache_t6 --element-type T6
```

接続Q8/T6パッチで、乾燥・湿潤・水位切替・せん断塑性・引張頂点・保存再開を確認しました。キャッシュ有無で変位、全17応力ひずみ値、累積塑性ひずみ、塑性乗数の差は0でした。行列、形状・厚さの無効化、メモリ上限での切替も差0です。

疎行列補正は24個の非対称・階数不足・拘束付き行列で独立した密行列解と比較しています。列スケールで重み付けした補正差の最大は3.52e-9、元の行列から再計算した正規方程式残差の最大は6.19e-15でした。無効入力・メモリ上限の拒否時に出力が不変であることも確認しました。

実際のブックと同じ入力の保存フレームでは、次の検査でキャッシュ行列、旧補正、新補正を同じ状態から比較できます。これは変位や材料履歴を確定しません。

```powershell
python tests/check_sparse_lm_excel.py --book C:/test/model.xlsm --checkpoint C:/test/model_out/stg03_SRM --out C:/test/lm_frame
```

旧DLLへの切替は `--expect-fallback`、メモリ上限への切替は `--expect-fallback --native-memory-limit-mb 0.0001` で検査できます。材料・履歴まで完全一致するキャッシュと異なり、別の分解順序を使う疎行列補正は丸めが異なります。非線形の経路や反復数まで一致するとは限りません。

検証ハーネスは、計算済みブックのコピーに残っている既知の `WaterFixtureDriver` を置き換えて再利用できます。元のブックは変更せず、内容を認識できない同名モジュールは削除しません。
