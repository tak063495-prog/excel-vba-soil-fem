# 静的保存状態の拘束変位検査と増分上限の画面入力

## 保存状態の再利用（#127）

Fs=1の静的保存状態を再利用するとき、復元された節点変位と現在の拘束変位目標を照合します。従来は初期化でゼロになった境界誤差を参照していたため、`node.csv` の変位と `dof.csv` の目標が不整合でも、全自由度が拘束されている場合などに再利用できていました。

復元後の内部力と外力の再検査に加え、`P3UpdateBoundaryDispError(1#)` で境界誤差を再計算してから既存の受理条件を適用します。不整合なら短絡再利用を拒否し、通常の静的再計算に進みます。

合成の変位制御モデルを実Excelで実行した結果、正常な保存状態は引き続き再利用されました。1節点の保存変位だけを1 mm変更した場合、旧版はその変位を再利用しましたが、修正版は再利用せず、正常な初回計算と同じ変位を再計算しました。

```powershell
python -B tests/check_static_resume_boundary_excel.py --book C:/path/to/current.xlsm --out C:/path/to/new-resume-evidence
```

旧版での再現確認には、修正前のブックと `--expect-legacy-corrupt-reuse` を使用できます。

## 増分上限の入力行（#125）

既存の操作パネル付きブックに `STATIC_MAX_STEP` がない場合、画面更新で「解析設定」の末尾に「静的増分上限」を追加します。既存行のセル位置・入力値・数式を維持し、画面側C列を内部設定へ連携します。既定値は0.2、有効範囲は0.000001～1です。

```powershell
python -B tests/check_static_max_step_ui_excel.py --book C:/path/to/current.xlsm --out C:/path/to/new-ui-evidence
```

この試験は既存画面から新キーを除いた状態を作り、移行・実際のC列の入力規則・再更新・保存再読込を確認します。C列の増分上限と初期分割数をともに1にして弾性モデルを実行し、実際の受理イベントの `lambda_target` も確認します。

合成モデルの実行記録は [static_safeguards_20261212.json](verification/static_safeguards_20261212.json) に保存します。入力ブックはコピーだけで実行し、元ファイルのSHA-256が変わっていないことを検査します。
