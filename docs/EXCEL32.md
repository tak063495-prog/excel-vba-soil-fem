# EXSSAS 1 m・32ビット版Excel向け試験版

**[Windows用の試験版をダウンロード（専用DLLなし）](../delivery/EXSSAS_1m_Phase8_Excel32_VBA.zip?raw=true)**

対象はメモリ8 GB、64ビットWindows、更新済みの32ビット版Excel 2016です。更新によってLarge Address Awareに対応した32ビット版Excel 2016は、64ビットWindows上で最大4 GBの仮想アドレス空間を利用できます。[Microsoftの解説](https://learn.microsoft.com/ja-jp/office/troubleshoot/excel/laa-capability-change)

物理メモリに余裕があっても、アドインや他のブックでアドレス空間が分断されると大きな連続領域を確保できない場合があります。**32ビット版Excel 2016実機での完走は未確認です。**

## 実行手順

1. 作業中のブックを保存してExcelをいったん終了し、ZIPを新しい書き込み可能なローカルフォルダに展開します。これまでの版と同じブック名なので、別のフォルダを使います。
2. `P8_VBA.xlsm` だけを開きます。「ファイル」→「アカウント」→「Excelのバージョン情報」でExcelのビット数が分かります。
3. 配布時の条件で計算する場合は **Alt+F8 → `P0_RunAnalysis` → 実行** を選びます。1 mメッシュを格納済みなので再作成やプレビューを省けます。自重からSRM探索までを実行します。
4. 計算開始後、ブックと同じフォルダの `P8_VBA.xlsm.startup.log` で `bits=32`、`arrays=2`、`BAND32_READY` の順に確認できます。最後の記録は大きな配列2本を確保できたことを示します。以降の進捗は `P8_VBA_out/run.log`、完了時は `P8_VBA_out/perf_summary.txt` を参照します。

メモリ不足の警告や強制終了があった場合は、再実行前に両ログの末尾を保存してください。参照パスが含まれる場合は共有前に伏せてください。[工程別のログの読み方](EXCEL2016_STARTUP.md)

## メモリと計算条件

節点24,568、要素12,117、自由度49,136、帯幅531です。倍精度の帯行列1本は 49,136 × 532 × 8 バイト、約199.4 MiBです。

- 32ビットの標準帯行列LUでは、元の行列を保持し、分解用の配列に格納してから拘束自由度の対角項を置き換えます。中間コピーを省き、主要な3配列約598 MiBを2配列約399 MiBに削減しました。配列を組立前に確保し、再組立時は同じ領域を初期化して再利用します。ログのMiB表示は小数点以下を切り捨てます。
- 事前に空き物理メモリ・コミット可能量・空き仮想アドレス空間を確認します。2配列分と予備256 MiBの余裕がないときや、連続領域の確保に失敗したときは理由を表示して停止します。これは開始時の判定であり、全工程の最大使用量は別途必要です。
- 計算精度、反復・収束条件、Fs刻み、終了幅、荷重停滞検出と高速化の設定値は元のPhase 8と同じです。試行をまたぐLUキャッシュは従来から64ビット限定です。32ビット版の所要時間は64ビット版と異なります。旧2次元ソルバー、混合圧密、ベンチマーク、実験的LDLTは従来の経路を使います。

## 試験条件

手元の64ビット版Excel Build 20625で、試験コピーの6モジュールの条件付きコンパイルを `Win64=False` 相当に切り替え、WindowsのJob ObjectでExcelプロセスのコミット上限を1,280 MiBに設定しました。専用DLLは使っていません。ポインター幅、仮想アドレスの断片化、32ビット固有の丸め、物理メモリ8 GBの環境までは再現していません。

- [自重開始試験](verification/excel32/gravity.json)では、SVG非対応の表示を2回実施し、空き300 MiBを模擬した停止後、同じExcelで解析ボタンから再試行しました。ピークは表示時約286 MiB、初回線形解まで約939 MiBでした。従来版はプレビューを省略し、上限2,048 MiBで比較しました。
- [SRM開始試験](verification/excel32/srm.json)では、別途64ビットDLL自動選択版で作成した自重完了データを、従来のVBA版と試験版で読み込みました。両方とも専用DLLなしでFs=1.000のSRM試行に入り、ステージ再計算の最初の連立方程式を解きました。試験版のピークは約921 MiBでした。
- 自重開始とSRM再開の各試験で、初回解49,136個の倍精度値がそれぞれ従来版とバイト単位で一致しました。いずれも自重ステージの最初の線形解で停止しています。試験版での1 m自重完了、強度低減後の収束、フルSRM、全工程の最大メモリは未確認です。
- [小規模モデルでのSRMと回帰試験](verification/excel32/phase8.txt)では、32ビット用処理と64ビット版のVBA・DLL自動選択・DLL厳密演算の4経路を検査しました。

### 開発用の再試験

[起動試験の環境](EXCEL2016_STARTUP.md)で展開済み試験版を指定します。2行目は同じモデル・解析条件で自重を完了したチェックポイントがある場合に実行します。試験は最初の線形解を保存した直後に中断します。配布ブックには試験用の中断処理を入れていません。

```powershell
python tests/check_excel2016_startup.py --book P8_VBA.xlsm --out gravity-check --simulate-win32
python tests/check_excel2016_startup.py --book P8_VBA.xlsm --out srm-check --simulate-win32 --gravity stg01_GRAVITY
python tests/check_phase7_checkpoint_excel.py --book P8_VBA.xlsm --out fixture --native OFF
python tests/check_phase8_excel.py --fixture fixture --dll-dir DLL --simulate-win32
python tests/test_phase8_srm_evidence.py
```
