# 1m・Fs=1施工変形解析と保存再開

①～⑤のうち、最初の1m施工解析・保存再開・力の釣合いの検証記録。
ベースはmain `8dc51c01ac62da82093f49e550d275453e94fbbe`。
修正ビルドは `20261202_DEFORMATION_RESTART_02`。

## 入力と検証範囲

元1mメッシュの24,568節点・12,117個T6要素・49,136自由度を使用した。
材料11・12のc=6,000kPa、全材料のE・ν・γ・φ・ψ、境界条件、3DLLを保持する。
材料11・12は元のSOIL・E=14,000kPaのままで、コンクリートの物性較正は行っていない。
基準入力の既存載荷行は未使用と記載された0変位拘束で、施工荷重とは扱わない。

実際の施工履歴が未提供であるため、ユーザー承認の仮定モデルとして
`GRAVITY → REFERENCE_U → LOAD` を指定した。
材料12の最上面（y=35.8m、x=40～130m）にq=10kPaを載荷する。
節点力はT6境界辺の整合荷重（端点1/6ずつ・中点2/3）とし、奥行1mの総追加荷重は900kN。
元のSRM入力・既往SRM結果は変更しない。実際の施工・実測変位を再現するモデルではない。

変形解析は `DEFORMATION_MODE=1`、`FLOW_POLICY=INCONSISTENT`、Fs=1。
元の収束条件（工学残差1e-5、補正比1e-4、厳密残差1e-8、Newton上限50、
線形探索上限4、材料点最大分割8・許容値1e-10）は変更していない。

## 修正

元の保存形式では確定したDpmat・Spmat・局所積分ヒントを保存しなかった。
連続計算のゼロひずみ増分評価はそれらを保持する一方、再開は弾性接線へ戻るため、
初回補正・反復数と自動増分分割に差が生じた。
さらに乾燥解析では、存在する累積塑性診断を再読込せず、再開後だけの部分履歴へ戻していた。
元mainでの1m比較では変位成分の最大差1.243722e-6mと履歴の欠落を確認した。

変形モードで次を保存・復元する。

* `constitutive_tangent.bin`：確定接線・局所積分ヒント。全検査を完了してから復元する。
* 応力・荷重ロック・累積塑性診断：17桁の科学表記で保存する。
* 乾燥した変形解析でも `plastic_cumulative.csv` を復元し、保存失敗・読込不完全をエラーにする。

バイナリはlittle-endianの6個の32bit整数（magic 0x44464331、version1、要素数、工程ID、
節点数、幅60）、続いて各要素4積分点×60個のDouble。
各点はDpmat9、Spmat48、有効フラグ、分割ヒント、容易積分回数の順。
1mモデルでは23,264,664byte。サイズ・寸法・工程・有限性・フラグ・整数範囲を検査する。
数値キャッシュは無効化して再組立てし、古い因子を復元しない。

モード0の従来保存形式は維持する。新しい変形モードの再開にはこの接線ファイルが必要で、
ファイルを持たない旧形式の変形チェックポイントは黙って弾性接線で続行せず拒否する。

## 独立検証

連続計算は自重から最終載荷まで実行し、一度Excelを終了した。
別のExcelインスタンスでREFERENCE_Uの保存地点から最終載荷まで実行する。
全24,568節点の全変位・施工差分変位、全48,468積分点の応力・累積塑性を比較する。
gauss.csvのex_pl～multは最後の局所増分であり、累積履歴とは区別する。

独立Python計算では節点座標・材料重量から自重・モーメントを求める。
さらにT6形状関数・ヤコビアン・Duffy積分から保存応力を節点内力へ戻し、
拘束自由度の反力と自由自由度残差を再計算する。VBAの剛性・内力・反力配列は使用しない。
検証許容値をソルバーの収束判定へ反映する処理はない。

## 1m実行結果

修正後は連続計算・別Excelからの保存再開とも最終工程までPASS。
連続計算は約24分19秒、保存再開は約6分50秒。
施工載荷は両方とも9増分・20Newton反復で完了した。

|比較・検査|結果|
|---|---:|
|全変位の再開最大差|3.6915e-15 m|
|施工差分変位の再開最大差|3.1919e-15 m|
|応力の再開最大差|7.2802e-11 kPa|
|累積塑性履歴の再開最大差|7.0166e-14|
|反力成分の再開最大差|2.5896e-11 kN/m|
|自重|79,541.6283863 kN/m|
|施工追加荷重|900 kN/m|
|最終鉛直支持反力|80,441.6283863 kN/m|
|応力から再積分した最終全体力の釣合い誤差／総荷重|9.3074e-14|
|応力から再積分した最終自由節点相対残差|8.8587e-8|

自重変位を除いた施工差分変位ベクトルの最大は0.0228844101m
（節点6016、x=40m、y=35.8m、Δux=-0.0105145090m、Δuy=-0.0203258783m）。
自重を含む全変位の最大は0.7034021986mであり、施工差分と区別する。
値は元の一定Eと仮定載荷に対する計算結果で、実地盤変位の較正結果ではない。

詳細は [全節点・全積分点の再開比較](verification/deformation_1m_20261202/verification.json)、
[自重の独立釣合い](verification/deformation_1m_20261202/independent_gravity.json)、
[施工後の独立釣合い](verification/deformation_1m_20261202/independent_loaded.json)、
[再開後の独立釣合い](verification/deformation_1m_20261202/independent_restart.json)。

基本回帰17ケース・施工／初期応力／水連成18ケースもすべてPASS。
従来モードの固定Fs解析は修正前の節点表と一致した。
塑性載荷・除荷・再載荷の再開をVBA OFFとnative AUTOで確認し、
接線7種類・累積塑性6種類の欠落／破損は状態変更やハンドル漏れなく拒否した。
[基本回帰](verification/deformation_1m_20261202/core.json)、
[施工回帰](verification/deformation_1m_20261202/staging.json)、
[VBA再開・破損検査](verification/deformation_1m_20261202/small_vba.json)、
[native再開・破損検査](verification/deformation_1m_20261202/small_native.json)。

②材料区分、③非線形剛性、④接合塑性履歴、
⑤飽和K0の実装完了をこの①の記録によって主張しない。

## 再実行

Windows・デスクトップExcel・VBAプロジェクトへのアクセスを使用する。
所有するExcelインスタンスのみを作成・終了し、各Excel試験は順次実施する。

```powershell
python tests/build_deformation_workbook.py --source <元1m.xlsm> --out <build>
python tests/run_deformation_1m_excel.py --source <build/candidate.xlsm> --expected-build 20261202_DEFORMATION_RESTART_02 --out <run>
python tests/check_deformation_1m_run.py <run>
python tests/check_deformation_checkpoint_1m.py --source <build/candidate.xlsm> --checkpoint <run/continuous/construction_1m_out/stg01_GRAVITY> --out <gravity.json>
python tests/check_deformation_checkpoint_1m.py --source <build/candidate.xlsm> --checkpoint <run/continuous/construction_1m_out/stg03_APPLY> --loaded --out <loaded.json>
python tests/check_deformation_checkpoint_1m.py --source <build/candidate.xlsm> --checkpoint <run/restart/construction_1m_out/stg03_APPLY> --loaded --out <restart.json>
python tests/check_deformation_restart_excel.py --book <build/candidate.xlsm> --native OFF --out <small-vba>
python tests/check_deformation_restart_excel.py --book <build/candidate.xlsm> --native AUTO --out <small-native>
python tests/check_deformation_regressions_excel.py --book <build/candidate.xlsm> --baseline-book <元1m.xlsm> --out <core>
python tests/check_deformation_staging_excel.py --book <build/candidate.xlsm> --out <staging>
```
