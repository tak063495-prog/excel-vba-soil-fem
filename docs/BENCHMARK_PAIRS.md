# 比較するブックとDLLの確認

既定の[照合ファイル](../tests/fixtures/benchmark_pairs.json)には基準版（Phase 5）と候補版（修正後のPhase 6）を順に登録しています。ブック全体、内部のVBAプロジェクト、DLL版では同じフォルダーの3個のDLLをSHA-256で確認してからExcelを起動します。配布ブックは開いて保存し直すとハッシュが変わります。元のファイルを使用してください。

## 配布版の比較

リポジトリ直下で実行します。Windows版Excel、VBAプロジェクトへのアクセス、pywin32、NumPyが必要です。DLL版では64ビット版Excelを使います。出力先は新しいフォルダーを指定してください。

```powershell
$env:MESH_REPEATS = "4"
python tests/compare_vba_band_mesh.py workbook/perf_20261212/VBA/2DSoilFEM_VBA_20261212.xlsm workbook/2DSoilFEM_VBA_P6_20261212.xlsm --report tests/tmp/band_mesh.json
Expand-Archive delivery/2DSoilFEM_DLL_P6_20261212.zip tests/tmp/dll6
python tests/check_perf_phase5_excel.py workbook/perf_20261212/DLL/2DSoilFEM_DLL_20261212.xlsm tests/tmp/dll6/2DSoilFEM_DLL_P6_20261212.xlsm tests/tmp/dll_comparison
```

VBA比較では2m、1m、2mの順を指定回数繰り返します。各版を独立に実行し、版・試験条件・反復番号・結果のハッシュ・例外をJSONに記録します。両版で完了した同じ反復だけを比較します。全試験完了かつ一致した場合のみ PASS（終了コード0）です。中断や後処理の異常は INCOMPLETE、完了して差がある場合は DIFFERENT です。いずれも終了コードは非ゼロです。

## 別の組合せを検証する場合

既定のJSONを別名でコピーし、対象のリリースやビルド記録と照合した参照ファイルで `python tests/benchmark_pair.py dll 参照ブック.xlsm`（DLLなしは `vba`）を実行します。出力を対応する `baseline` と `candidate` に登録し、比較コマンドに `--manifest 別名.json` を追加します。比較直前の入力から期待値を自動生成すると取り違えを検出できません。

1スレッド試験では検証用の同じ疎行列DLLを両版に置き、そのハッシュを両方に登録します。DLL比較の `--exact` で4種類のCSVの完全一致を要求できます。
