# 操作説明書

**最新　[12月17日版 PDF・252ページ](2DSoilFEM_Manual_20261217.pdf?raw=true)**　／　[原稿](2DSoilFEM_Manual_20261217.md)　／　[Phase 8の設定](../PERF_PHASE8_SRM.md)　／　[実測ログ](../verification/phase8_srm_1m/README.md)

第39章に、EXSSAS 1 mの自動SRMの手順を追加しました。第1～38章の開始ページは従来どおりです。

| ページ | 第39章で確認できること |
|---:|---|
| 249 | DLLなし・DLL自動選択・DLL厳密演算の選び方と高速化の5項目 |
| 250 | キャッシュ上限 `SRM_CACHE_MIB`（初期値512 MiB）の変更・確認・復元と実際の使用量 |
| 251 | 荷重幅の予測と継承、比較行列の疎行列化、LU分解の高速化 |
| 252 | 荷重停滞時のFOSの読み方、3方式の計算時間とExcelのピークメモリ |

Phase 6 の基本ブック　[DLLなし版](../../workbook/2DSoilFEM_VBA_P6_20261212.xlsm?raw=true)　／　[DLL版](../../delivery/2DSoilFEM_DLL_P6_20261212.zip?raw=true)

保存メッシュを使う手順は5ページ、7画面とショートカットは6～10ページです。第4章以降の例題には当時の画面と数値を残しています。配布モデルと例題は入力が異なります。

再生成には Python、Markdown、PyMuPDF、Chrome または Edge を使います。このフォルダーで次を実行します。

```powershell
$env:MANUAL_PUBLIC_REF = 'main'
$env:MANUAL_PDF_TITLE = '2D Soil FEM 操作説明書 20261217'
python build_manual_pdf_v2.py 2DSoilFEM_Manual_20261217.md 2DSoilFEM_Manual_20261217.pdf
```

**履歴　[12月13日版 PDF・248ページ](2DSoilFEM_Manual_20261213.pdf?raw=true)**　／　[原稿](2DSoilFEM_Manual_20261213.md)　／　[Phase 7 再開用ZIP](../../delivery/EXSSAS_1m_Phase7_DLL_159.zip?raw=true)

第38章（247～248ページ）に、EXSSAS 1mの自重完了時点から別PCで再開する手順、荷重停滞の検出条件、Fs＝1.275の停止例と再照査の方法を追加しました。第1～37章の開始ページは従来どおりです。

**履歴　[12月12日版 PDF・246ページ](2DSoilFEM_Manual_20261212.pdf?raw=true)**　／　[原稿](2DSoilFEM_Manual_20261212.md)

**履歴　[1024版 PDF・242ページ](2DSoilFEM_Manual_20261024.pdf)**／[原稿](2DSoilFEM_Manual_20261024.md)／[確認結果](../MANUAL_FIXED_STRESS_VALIDATION.md)。全37章、解析例1～23と11-Bを第13～36章へ連続配置。道路拡幅・擁壁・トンネル・支持力・時間連成の施工計画と出力整理を補足しました。[今回の改訂・PDF Issue対応・確認記録](../MANUAL_PRACTICE_REVISION.md)。既存例の確認値表131行を保持し、混合T6、工程別fixed-stress時間連成の赤枠付き操作、理論解・独立連立解との比較、盛土・掘削・埋戻し・水位変動とSRM、巻末用語集を追加しました。PDF内の配布・資料リンクはmainです。

作成：`MANUAL_PUBLIC_REF=main MANUAL_PDF_TITLE="2DSoilFEM 操作説明書 20261024" python build_manual_pdf_v2.py 2DSoilFEM_Manual_20261024.md 2DSoilFEM_Manual_20261024.pdf`。Windows PowerShellでは各環境変数を`$env:変数名`で指定します。

[1024版 基本斜面の計算済みブック・DLL・入力](examples/manual24_basic.zip)／[生ログ・独立検算・画面記録](../manual24-evidence/20261024/README.md)。


**1023版：[2DSoilFEM_Manual_20261023_WATER_02.pdf](2DSoilFEM_Manual_20261023_WATER_02.pdf)（201ページ、表紙・しおり・ページ番号・目次リンク付き）**（従来の170ページ版 [0751版](2DSoilFEM_Manual_20261022_0751.pdf) も保持）／原稿 [2DSoilFEM_Manual.md](2DSoilFEM_Manual.md)／作成 `python3 build_manual_pdf_v2.py 2DSoilFEM_Manual.md 出力.pdf`／計算例のブックとログは [examples/README.md](examples/README.md)。

水条件は理論の次の第8章へ移し、基本操作の第4章にも入力セル一覧と実Excel画面を追加しました。入力水位と計算水頭・流束の見分け方、工程IDで指定するONE_WAY、水位変更・空洞浮力・JOINT・湿潤斜面SRMのモデル図と結果を掲載しています。将来のfixed-stress時間圧密用の予約欄は、現行機能と区別して説明します。旧第8～24章は第9～25章へ繰り下げ、既存19章の本文は章参照・ページ参照を除いて保持しました。図と説明文の改ページ分離を防ぎ、用語集の参照を更新しています。表紙は従来の斜面入力メッシュ、用語集は巻末です。[今回の入力・表示・実計算の検証](../WATER_DISPLAY_VALIDATION.md)。Issue #35の訂正も保持しています。[訂正対応の履歴](../reviews/groundwater_release23_issue35.md)。前版[WATER_02・178ページ版](2DSoilFEM_Manual_20261022_WATER_02.pdf)も保持します。

[JOINT入力済み例題14冊](examples/joint_water_examples.zip)／[JOINT検算・全ログ・受入一覧](../JOINT_WATER_VALIDATION.md)／[本文保持とPDF確認](../joint-water-evidence/20261022/manual_checks.json)。地下水の[入力済み例題](examples/groundwater_examples.zip)と[従来の検証](../GROUNDWATER_VALIDATION.md)、[WATER_01・176ページ版](2DSoilFEM_Manual_20261022_WATER_01.pdf)も保持します。

[今回の入力済み・計算済みブック集](examples/water_display_examples.zip)／[生ログ・CSV](../water-display-evidence/20261022/calculation_logs.zip)／[全成分照合](../water-display-evidence/20261022/water_display_check.json)。PDFの公開先を固定する場合は、`MANUAL_PUBLIC_REF`に対象ファイルを含むコミットSHAを指定して組版します。

旧版の詳細操作説明書（122ページ）は下に残しています。

# 詳細操作説明書の改訂

[詳細操作説明書 PDF・122ページ](2DSoilFEM_Detailed_Manual_20261020.pdf)

UI_05の操作補訂とUI_04の既存実計算を含む主要な入力・計算・施工例・支持力・表示・設定を一冊として組み直しました。機能別の掲載・実計算・制約の一覧を冒頭に掲載し、全機能・全入力組合せを検証済みとする仕様書とは区別しています。用語集を巻末へ移し、目次・しおり・ページ参照を統一しています。表紙は初版と同じ斜面入力メッシュ（1,005節点・306Q8要素）へ戻しました。解析後のせん断帯ではありません。

| 章 | 開始ページ |
| --- | ---: |
| 第1章 / はじめに | 3 |
| 第2章 / モデル入力 | 14 |
| 第3章 / 解析条件と収束 | 30 |
| 第4章 / 施工例A：掘削と再盛土 | 48 |
| 第5章 / 施工例B：擁壁とSRM | 58 |
| 第6章 / 施工例C：アンカー相当力 | 71 |
| 第7章 / 施工例D：トンネル | 74 |
| 第8章 / 施工例E：水平・斜面の支持力 | 79 |
| 第9章 / 結果と増分図の読み方 | 86 |
| 第10章 / 保存・比較・トラブル対応 | 95 |
| 付録A / 設定一覧 | 103 |
| 付録B / 根拠と再現 | 114 |
| 付録C / 用語集 | 118 |

## 応用操作の補訂（A1-A4）

122ページ版では保存メッシュの拘束変更を17ページ、道路の形状変更実習を57ページに追加。点17/18のYを4→5mにした実計算は352節点/103 Q8、11工程PASS、最終反力1899kN（元1842+57kN）です。角度WARN4要素は残り、SRM・精度収束の検証とは区別します。

[形状変更の計算済みブック・入力・全結果・ログ](construction-evidence/20261021/manual-applied/README.md) / [A1-A4と編集整合性の対応表](../reviews/2DSoilFEM_manual_applied_response_20261021.md)。初回実習の表示操作、断面力後処理の入口と適用範囲も補いました。現行XLSM/VBA/DLLと既存計算値は保持し、ブック配布ZIPのREADMEだけページ数案内を更新しています。

## レビュー対応：最初の実習とUI_05

SRM凡例の追加訂正：「最後の有効行のSRM」がFs探索です。後続に有効なLOAD等があるSRMは途中判定になります。[訂正と101/102項目の保存確認](../reviews/2DSoilFEM_srm_legend_followup_20261021.md)。PDFのSRM説明（現p.35）と計算コードの意味は保持しています。

PR28再レビューN01-N05も反映しました。解析時のDISP=0凡例、点列I列、JOINTの内部力と保存値の符号、旧UI_04の閲覧と現行UI_05への入力移行を訂正。[再レビュー対応表](../reviews/2DSoilFEM_manual_rereview_response_20261021.md) / [追加の94・143項目のExcel確認と2回の道路解析ログ](construction-evidence/20261021/manual-rereview/README.md)。ページ数は122へ拡充、汎用原版と道路実習ZIPはUI_05の名称を保って凡例訂正版へ更新しています。

R01–R16の指摘を踏まえて122ページへ再構成。初回道路実習は9ページから、取得先へのクリック可能なリンク、入力の消去範囲、材料割当、WARNの判断、保存/再表示とチェックポイント再開、手計算、γ変更の実計算を追加しました。

[対応表と検証の限界](../reviews/2DSoilFEM_manual_response_20261021.md) / [UI_05道路実習ZIP・全実測ログ・38項目Excel確認](construction-evidence/20261021/manual-review/README.md)。配布原版はUI_05へ更新し、過去のUI_04ケースZIP・計算値は履歴として保持します。新しいA/B図は保存数値を使って符号対応を修正した表示処理で再描画しました。

## 擁壁の曲げモーメントを整理する例

第5章61–67ページへ、応力特異点と断面力の違い、厚さ方向の分割・固定断面、出力設定、符号とN/V/M積分式を統合しました。既存の粗密2メッシュの工程3・Fs=1の保存4GP応力から38断面を再整理しています。新規Excel解析ではありません。底盤の局所釣合いのずれが残るため、設計用に収束した値とは扱わず、次に必要なメッシュ・応力復元・境界力の確認も明記しました。

[再現コード・38断面CSV・検算・図](construction-evidence/20261021/wall-moment-guide)。ブック・VBA・DLLと元の計算条件は変更していません。

## 既存の斜面SRM検証例

第3章38–45ページに、INCO_24で完了したGriffiths–Lane/Pruška再構成斜面の8ケースを統合しました。入力c・φ・ψ、形状と境界、Fs区間、材料内力残差、全変位・ひずみ、所要時間を公開記録から照合。Pruška H7でφだけ10→20とした比較、φ0例のc・形状の違い、関連/非関連流れとDAVIS換算を説明します。古い実行版の結果であることを明記し、現行UI_04の新規実行や純粋なcだけの感度試験とは扱いません。

[集計・作図・出典と元ログへのリンク](construction-evidence/20261021/slope-srm-guide)。図に使うφ20粗密2状態は倍率1の11×11点Q8形状検査に合格。全ひずみ図と最終増分図も区別しています。

## 出力設定と実際のExcel操作画面

操作パネル・材料・メッシュ設定/確認・施工ステージ・解析設定・出力/増分設定・結果表を実Excelで撮影し、対応する章へ配置しました。目的別の出力選択表では、施工比較、荷重–沈下、SRM区間/残差/時間、増分図、再開に必要な設定と元データ列を説明します。工程別変位/反力とSRM試行の整理図は公開済み実計算から作成し、最大変位ノルムと最大絶対成分、代表Fsと最後の成功Fsを区別しています。

[実画面・元データ・図の再作成](construction-evidence/20261021/output-guide)。この追記のための新規解析・アプリ変更はありません。

## 今回の実計算と図

- 斜面上のL型擁壁と背面盛土：1857節点・580要素、DAVISの施工後SRM。A/B図はこの計算の同じ収束済み状態からExcelが生成したSVGです。変形倍率1で全有効要素の積分点Jacobianが正であることを確認しました。
- 流れ則比較：同じ3383節点・1074要素、同じ材料・支持・施工・DLL・出力・収束/SRM条件でFLOW_POLICYだけを切替。INCONSISTENTは時間で中断せず、ソルバー本来の終了まで実行しました。Fs区間の解釈、全6766変位成分、残差、各Fsの反復と時間を保存しています。DAVISは材料換算による近似であり、同じ材料則の速度スイッチではありません。
- アンカー相当力（INCONSISTENT）：擁壁の頭部と定着側へ等大反対向きの合力50kNを分配し、載荷後の施工状態とSRMを計算。合力・合モーメントが0であることも検査しました。専用アンカー要素、軸剛性、引抜き、自由長等の解析ではありません。
- アンカーの同入力DAVISは載荷工程4で非収束となり、SRMには進みませんでした。DLLをOFFにしたVBAでも同じ停止を再現し、DLL固有の不具合とは確認できませんでした。
- トンネル：内空天端まで20.0m、内空径8.0m、掘削外径8.6m、支保厚0.3m。497節点・160要素の共有Q8メッシュで上半/下半掘削と支保への切替、その後のSRMを計算しました。3次元切羽効果や専用応力解放率は表現しません。
- 道路拡幅の掘削・別材料再盛土は、現行原版のコピーで形状メッシュ作成から11工程をあらためて実解析しました。328節点・95要素、INCONSISTENT、3.932870秒。工程別の全節点変位、反力、自重、材料切替、図を新しい記録へ保存しました。今回の道路例は施工11工程で、新しいSRM安全率を主張していません。
- 水平地盤・斜面の支持力例は、載荷幅2mの一様な追加沈下1～50mmと反力の関係を16ケース実計算。粗688節点/209要素、細2629節点/836要素を比較。50mm時の細メッシュ平均圧力は水平364.9484kPa・斜面366.2651kPa、比較条件の粗密差の最大絶対値は3.1434％です。剛体基礎や片側接触はモデル化せず、極限支持力・許容支持力・現場載荷試験の観測値とは区別します。
- メッシュの点・境界・共有点・格子間隔の入力、品質修正候補の確認/採用/取消、修正後の載荷と材料の見直しをモデル入力章へ統合しました。

細メッシュINCONSISTENTの最終数値収束状態は、倍率1の変形後形状を11×11点で調べると一部要素が反転しました。厳格な形状検査は不合格です。この状態の変形図は見本に使わず、比較JSONと全変位CSVに警告を残しています。A/Bは形状検査に通った粗メッシュDAVIS例、表紙は初版の斜面入力メッシュです。

トンネルのSRMはFs=3まで収束したLOWER_BOUNDで、非収束側は未取得です。最終支持反力と自重の差−0.00512311kNは自由節点の残差合計で説明され、両方を含む鉛直釣合い差は3.38e−9kNです。

壁・支保は連続体STRUCTです。仮の高い強度とI=0を設定し、保存された塑性増分0・降伏関数を検査しました。STRUCT名だけで弾性固定やSRM対象外になるわけではありません。土と壁は共有節点で接続し、この実例にはすべり・開口JOINTを入れていません。

通常の結果ボタンは最終工程を表示します。本書の施工段階図は保存された数値から再描画したものです。Excelで過去工程を比較する場合は、同じ初期入力のコピーで後続工程のE列を0にし、最初から計算する手順を用います。

## 今回追加した道路・支持力の記録

- [道路拡幅11工程・計算済みブック](construction-evidence/20261021/road01_workbook.zip)
- [水平地盤の支持力例・細メッシュ50mm](construction-evidence/20261021/bearing_flat_fine_s050000_workbook.zip)
- [斜面地盤の支持力例・細メッシュ50mm](construction-evidence/20261021/bearing_slope_fine_s050000_workbook.zip)
- [支持力の全16ケース・粗密比較](construction-evidence/20261021/bearing_summary.json)
- [新しい入力・結果・検算記録](construction-evidence/20261021)

支持力入力は自重後の各節点uy0を基準に、DISPへuy0−追加沈下を設定します。結果節点J列の反力Yを集計し、H列の外力と混同しません。テンプレートのLOADは初期無効で、専用ドライバーが基準取得後に有効化します。

## 計算済みコピー・再現用入力

- [擁壁・施工後SRMの計算済みブック](construction-evidence/20261020/wall_davis08_workbook.zip)
- [アンカー相当力・SRMの計算済みブック](construction-evidence/20261020/anchor_inco_workbook.zip)
- [トンネル掘削・支保・SRMの計算済みブック](construction-evidence/20261020/tunnel10_workbook.zip)
- [入力JSON・コマンド・出力仕様](../../tests/manual_cases/README.md)
- [独立検算コード](../../tests/check_manual_case.py)（Python / NumPy、入力は解凍したresult.json）
- [全変位の再比較コード](../../tests/compare_manual_flows.py)
- [同一メッシュの流れ則比較記録](construction-evidence/20261020/flow_comparison.json)

各ZIPには同名XLSMと同じ単一DLLを入れています。別フォルダーへ展開し、元ブックを残してください。新しい計算は専用コピーへの入力だけで行い、各実計算当時の配布XLSM・VBA・DLLを保持しました。今回のUI_05補訂は上記の記録へ分けています。全非空コードモジュールの一致、原版SHA-256、実行前VBAコンパイルを確認しました。

新しい[計算記録](construction-evidence/20261020)のresult.json.gzは、各工程の全節点・要素・増分・設定・診断を含む元JSONのgzip圧縮です。CSVログ、全変位比較CSV、独立検算結果、元SVG/図も保存しています。Fs区間・上限到達・未確定を区別し、物理破壊や設計安全率の確定値とは扱いません。実行時間は少数回の実測であり汎用の速度保証ではありません。

## PDFと数値の確認

全122ページをPopplerで画像化し、ページ一覧と主要実図を確認。自動検査では全ページ番号、空白ページ・置換文字、各予定ページの収まり、巻末用語集を検査しています。数値はQ8形状関数から参照/倍率1変形後Jacobian、固定変位、増分の主値、施工段階の自重と反力、構造材料の非塑性化を独立に照合しました。

[検証記録とSHA-256](manual_validation_20261020.json)。既存実計算の元UI_04ブックは`1e46355ca510b05509b92beaef712118417bceea171ff40ce02b0226cd5e9a06`、DLLは`ad5c2ae81512ba8e977002415a6a5339b621c00a1bbabe5092559f8a7f9e0797`です。
