# EXSSAS地盤条件の取込（検証中）

元の`.xlsm`を保存せず、マクロを実行せずに、点・地層・材料・水位・上載荷重を読み取る。安全率の保存キャッシュは正解値として使わない。単位はm・kN・kPa・度。

## 入力とモデル作成

```powershell
python -m pip install -r tools/requirements-exssas.txt
python tools/exssas_ground.py EXSSAS_input.xlsm --out ground.json
python tools/exssas_soil.py EXSSAS_input.xlsm --out case.json --mesh-area 12 --young 10000 --poisson 0.3 --dilation 0
```

E・ν・ψはEXSSASの入力には存在しない。この例の値は仮定であり、層別の実測値を意味しない。微小変形・平面ひずみとし、`DEFORMATION_MODE=0`を明示してテンプレートの大変形設定を引き継がない。`--associated`はψ=φとする別の感度ケースで、`--dilation`と同時には指定しない。

γtとγsatは全単位体積重量として保持し、γwは元入力から読む。水中重量に置き換えたうえで水圧を再適用することはしない。部分水位線の範囲外は水圧ゼロとし、静的HYDROSTATICの`GW_PROFILE_OUTSIDE=DRY`を明示する。元VBAの水位区間は末端半開区間であり、FEM境界節点では区分場の片側値を扱う。

材料境界を共有するT6メッシュを作り、水圧とγt/γsatは既存FEMの積分点処理へ渡す。上載荷重は水平幅に対する鉛直荷重を、二次要素の整合節点力へ変換する。鉛直な地表面に余分な荷重を与えない。

外水圧のAUTOは上向きの地表辺に限られるため、水位範囲内の水没した垂直地表辺には`EXPOSED`を明示する。最後の水位Xは元の半開区間に従い除外する。水圧の合力・モーメントを独立に積分して入力JSONへ記録し、結果チェッカーは反力・自重・上載荷重・外水圧の釣合いも検査する。これは安全率の確定とは別の必要条件。

```powershell
python tests/check_exssas_exterior_excel.py --book build/candidate.xlsm --out exterior_audit
```

この実Excel試験は、水位線の最初のXにある部分水没の垂直面について、既知の三角形水圧分布の合力・モーメントと、入力・等価節点力・反力を照合する。

底面XY・左右側面Xの拘束、奥行き1m、外水圧AUTOと垂直面の明示指定は、この変換器で追加する解析仮定。EXSSASの横切らない線や探索範囲を地盤の支持条件には変換しない。地震時・深さ依存cなど未対応の条件は黙って落とさず拒否する。

## Excelへの投入

現行64モジュールを取り込んだテンプレートを既存`tests/build_deformation_workbook.py`で作成した後、次で入力のみを準備できる。

```powershell
./tests/run_groundwater_fixture.ps1 -Book build/candidate.xlsm -Fixture case.json -Out prepared_case -PrepareOnly
```

`PREPARED_NOT_CALCULATED`は未解析を意味する。既存結果・Fsを無効化し、テスト用モジュールを除去してコンパイル・保存する。仮定と元セル・SHA-256は同じフォルダの`input_fixture.json`に残る。

試算は別の出力先で実行する。

```powershell
./tests/run_groundwater_fixture.ps1 -Book build/candidate.xlsm -Fixture case.json -Out trial_case -Flow INCONSISTENT
python tools/check_exssas_result.py case.json trial_case/result.json --flow INCONSISTENT --out qualification.json
```

`DAVIS`はc・φ・流れ則を換算する別のモデル。INCONSISTENTの失敗を隠すために自動で切り替えない。特異行列・材料計算失敗・未完了を物理破壊やFs=0として扱わない。

### c=0・ψ=0の引張頂点

既定の純Mohr-Coulombでは、ψ=0のせん断塑性流れに体積変化がないため、引張平均の試行応力をc=0の頂点へ戻せない。`--cohesionless-tension-apex`は`MC_ZERO_PSI_C0_TENSION_APEX=1`を設定し、この場合に限り、ゼロ引張強度の関連流れを加える明示的な複合材料モデル。既定0の従来則とその拒否試験は維持する。c>0、ψ>0の一般的な引張カットオフを実装したものではない。

せん断のc・φ・ψは変更しない。頂点での塑性ひずみを、等方引張流れと、体積ゼロの6本のせん断流れへ分解する。材料演算は専用DLLへ渡さずVBAで評価する。この拡張での非関連Newton補正行列には、`MC_TENSION_APEX_DAMPING`（既定0.05、0より大きく1以下）の比率で弾性剛性を加え、ゼロ頂点接線を正則化する。内部力、材料接線の記録、流れ則、確定状態、残差の合格条件は同じまま。行列が棄却された場合の弾性補正再試行も、材料則を変更しない。

引張の関連流れとせん断の非関連流れを分ける背景：[Itasca Mohr-Coulomb model](https://docs.itascacg.com/itasca950/common/models/mohr/doc/modelmohr.html)。この限定的な頂点拡張を、文献の全モデルと同一とはしない。

```powershell
python tools/exssas_soil.py EXSSAS_input.xlsm --out case_with_tension_flow.json --mesh-area 12 --young 10000 --poisson .3 --dilation 0 --cohesionless-tension-apex
python tests/check_tension_apex_excel.py --book build/candidate.xlsm --out material_audit
```

後者は実VBAで、従来則の拒否、独立した非負錐分解、3次元弾性応力の再構成、接線の差分照合を行う。E=5,000/10,000/20,000 kPa、ν=0.2/0.3/0.4を含む材料点試験であり、地盤全体の安全率の感度確認とは区別する。

`--apex-correction`は関連流れ・Davis換算にも同じ補正行列の正則化を明示的に適用する。`--native-water-tangent`はVBAで求めた材料接線の要素積分に既存DLLを使い、材料演算そのものはVBAに残す。どちらも既定では無効。

取込ケースは既存の`NEWTON_PROGRESS_CONTINUE=1`、`STATIC_KEEP_ACCEPTED_STEP=1`を設定する。残差が低下する間の反復継続と、受理済み荷重刻みの維持により、既定の反復回数だけを理由とする余分な細分化を避ける。残差・変位補正の許容値は変えない。`SRM_REUSE_STATIC_FS1=1`は、静的な自重・荷重段階が完了し、既存の残差・拘束条件検査を満たす場合だけ、その状態をFs=1の確認に再利用する。固定Fs=1にも適用し、それ以外の強度低減試行は再計算する。

```powershell
python tests/check_exssas_srm_excel.py --book build/candidate.xlsm --out srm_audit
```

この試験は合力の既知な矩形地盤で、再利用有無の応力・変位・反力の一致と、既知上限を超える数値収束値の棄却を実Excelで照合する。入力は解析前にも保存し、失敗時のブックにテンプレートの古い入力やFsを残さない。

### 任意の非対称疎LU

`NATIVE_SPARSE_LU=1`は追加DLLの`sfslu_solve_csr`を使用する。非対称なCSR行列を対称化せず、行・列のスケーリング、COLAMD並べ替え、ピボット付きSparseLUで解く。元のスケーリング前の行列に対する残差を反復改良で確認し、合格するまで解をVBAへ渡さない。DLL不在、旧DLL、特異行列、非有限値、残差不合格は既存のBAND/GMRESへ戻す。既定0の既存経路を維持する。

既存のEigen 3.4.0ヘッダーを指定して`native/build_sparse.cmd <Eigenのディレクトリ>`で構築する。`tests/check_sparse_lu_native.py`は独立したNumPy解との比較、ゼロ対角で可逆な非対称行列、スケーリング、入出力の共有、失敗時の出力不変を検証する。従来の対称疎LDLTの試験も継続する。

## 表層と結果の解釈

`--global-interval`は固定Fs試行と排他的な任意設定。`SRM_ANALYTIC_UPPER_INTERVAL=1`、探索刻み0.15、許容幅0.005を設定し、収束したFEM試行と適用可能な乾燥c=0自由面の解析上限から、安全率を区間推定する。既定は無効。正の解析上限がない入力は拒否し、上限を超える次の試行は区間内部へ制限する。

結果の判定は`FEM_ANALYTIC_UPPER_INTERVAL`。上端は`FOS_UPPER_ROLE=ANALYTIC_SURFACE_BOUND`、`FOS_FAIL=NA`と記録する。数値非収束や物理破壊を確認した意味ではない。下端は収束したFEM試行であり厳密な下界ではない。中点・幅を出力するが、表層細分化と材料仮定の検証を別に行う。上端に達する前に解法が停止した場合は、未解決の試行から最小安全率を捏造しない。

```powershell
python tools/exssas_soil.py EXSSAS_input.xlsm --out exssas_global.json --young 10000 --poisson .3 --dilation 0 --cohesionless-tension-apex --sparse-lu --apex-correction --native-water-tangent --surface-layer 5 --surface-depth .1 --surface-area .005 --global-interval
python tests/check_srm_analytic_interval_excel.py --book build/candidate.xlsm --out interval_role_audit
```

後者の矩形は分岐試験用の人工上限を与えた既知解であり、その矩形の物理的なFsを主張しない。通常刻み・上限内への刻み制限・上限欠落の拒否と、出力で上端を破壊側と表示しないことを検査する。

`--surface-layer 5 --surface-depth .1 --surface-area .005`のように、指定材料の表面近傍を細分化できる。物理材料は追加せず、c・φ・重量・地表形状を変更しない。細分化による収束や材料則の成立は別途確認が必要。

追加生成点は既定20,000点で制限し、上限に達したメッシュや指定最大面積を満たさないメッシュは拒否する。細い交差部で角度制約が過剰な分割を要求する場合、`--mesh-min-angle 0`で角度制約を明示的に外せる。面積・材料境界の検査は継続するが、細長い要素の精度と安定性を別途確認する必要がある。既定は最小角15°、水位区分に適合させる共通メッシュは既定で角度制約なし。

乾燥したc=0の自由斜面には、極めて浅いすべりによる全体安定の静的上限`tan(phi)/tan(beta)`がある。この静的な必要条件はE・ν・ψに依存しない。斜面の直下に薄い三角形を取ると、底面角度をθとして、`tan(phi)/Fs<tan(theta)`では底面の許容摩擦力も右端の圧縮力も水平力を同じ向きへしか出せず、正の自重と釣り合えない。θを地表角βへ近づけた極限を、全体Fsの上限として使う。限定された最小深度の照査には適用しない。

関連流れの上界運動でも同じ極限となる。Davis換算・ψ=0では別の上限`tan(phi)*sqrt(1/tan(beta)^2-1)`（0<beta<45°）となる。これより高いFsの数値収束は、表層を解像していない可能性を示す。追加チェッカーは該当値を棄却するが、チェッカーの通過だけでFsを確定しない。無限斜面式の背景：[USACE EM 1110-2-1902, Appendix C](https://www.publications.usace.army.mil/Portals/76/Publications/EngineerManuals/EM_1110-2-1902.pdf#page=85)。

取込器はこの値を`SRM_GLOBAL_FS_UPPER`と`SRM_GLOBAL_DAVIS0_FS_UPPER`へ設定する。VBA本体も、これを超える数値収束試行を照査未完了として停止し、破壊上限や安全率へ採用しない。通常ケースの既定値は無効（静的上限0、Davis上限-1）。地形・材料・水位・照査範囲を編集したら、これらの上限も再評価する。

EXSSASの限定円弧探索・最小深度条件と、FEMの全体的な強度低減は異なる照査範囲。共通の土質・水位を入れたことだけで、両者のFsが一致するとはしない。

## 検証

```powershell
python -m pytest tests/test_exssas_ground.py tests/test_exssas_soil.py -q
```

型・式入力の拒否、元ファイル不変、鉛直面、部分水位、面積と材料境界、整合荷重の合力と一次モーメント、未確定結果の扱いを検証する。第三者のEXSSASブック・VBAは同梱しない。
