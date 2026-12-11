# 引張頂点をVBAへ戻す任意の材料計算経路

`MC_ZERO_PSI_C0_TENSION_APEX=1` のとき、従来は全ての材料点をVBAで評価します。`NATIVE_MC_APEX_FALLBACK=1` を指定すると、通常の弾性・スペクトル戻しを既存の材料DLLで評価し、DLLが未対応と判断した要素を元のVBA処理へ戻します。頂点戻し、サブステップ、差分接線などの拒否条件はDLL側に残ります。DLLや材料則は変更しません。

既定値は `0` です。水条件がある場合は `NATIVE_DRY_WATER=1` も必要で、全積分点が厳密に乾燥している要素だけをDLLで評価します。湿潤・部分湿潤要素、連成水条件および既存の可用性チェックは従来どおりです。

この設定は計算経路の選択です。強度、せん断ダイレイタンシ、複合引張頂点流れ、荷重履歴、収束許容値を変更しません。Davis近似への切替でもありません。高速化の効果は、乾燥要素とVBAへ戻る要素の割合に依存します。

## Excelでの確認

変更した `FEMNativeMat.bas`、`FEMIo.bas`、`FEMUiValidation.bas` を取り込んでVBAをコンパイルしたブックと、対応する既存DLLを同じフォルダに置きます。以下のテストは人工的な接続パッチを使用し、利用者の地盤データは必要ありません。

```powershell
python tests/check_native_mc_apex_hybrid_excel.py --book C:/test/model.xlsm --out C:/test/apex_q8 --element-type Q8
python tests/check_native_mc_apex_hybrid_excel.py --book C:/test/model.xlsm --out C:/test/apex_t6 --element-type T6
```

乾燥・湿潤・水位切替・弾性・塑性せん断・引張頂点を含む同じ入力を、設定0と1で解析します。変位、4応力成分、累積塑性ひずみと塑性乗数を比較し、両経路で保存・再開も確認します。DLLでの乾燥要素処理と頂点でのVBAへの切替が実際に発生することも検査します。

同じモデルのブックと保存フレームに対し、確定状態を変更せず試行内力・応力・接線・塑性履歴を比較できます。前のテストが生成した `baseline` 内のブックと `stg03_WATER` フォルダを渡します。

```powershell
python tests/check_native_mc_apex_state_excel.py --book C:/test/apex_t6/baseline/apex_policy_baseline.xlsm --checkpoint C:/test/apex_t6/baseline/apex_policy_baseline_out/stg03_WATER --out C:/test/apex_t6_state
```

試行摂動は0、1e-12、1e-10、1e-7です。固定自由度を含む摂動は材料評価だけに使い、確定状態や成功増分数に変更がないことを検査します。これらの一致確認だけから、任意の地盤の安全率やすべり面が確定したとは判断しません。
