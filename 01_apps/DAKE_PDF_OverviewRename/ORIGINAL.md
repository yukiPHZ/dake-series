# ORIGINAL.md

## 正本宣言

このファイルは `DAKE_PDF_OverviewRename` の真の正本です。

README.md、DAKE_META、release_body.md、booth_product.txt、Store表示、実装指示書は、このファイルから派生するビューです。矛盾がある場合は本ファイルを優先します。

## 基本情報

- app_id: `dake_pdf_overview_rename`
- title: `DakePDF俯瞰名前変更`
- short_title: `PDF俯瞰名前変更`
- category: `PDF`
- status: `available`
- version: `1.0.3`
- published_version: `1.0.3`（2026-12-31 本人実機Human Review PASS・正式出荷承認済み）
- app_type: `market`
- completion_goal: `formal_release`
- price: 1480円
- distribution: GitHub Release / BOOTH / dakeapp.com / Store
- target_platform: Windows
- folder_name: `DAKE_PDF_OverviewRename`
- exe_name: `DakePDF_OverviewRename.exe`
- booth_url: https://peakheadz.booth.pm/items/8798555
- store_url: https://store.dakeapp.com/product/?id=dake_pdf_overview_rename
- stripe_payment_link: https://buy.stripe.com/28EbJ143D5439WEgad0gw1r
- payment_status: stripe_ready
## v1.0.3 正式出荷（2026-12-31 Human Review PASS）

正式v1.0.2を基点に、(1) Windows Explorerのフォルダ1件のDnD読み込み、(2) カードごとの「不要」チェックで一覧順に `不要.pdf`、`不要1.pdf`…を割り当てる一括リネーム、(3) Tab/Shift+Tabで次/前の編集可能な名前欄と、開いている大プレビューを連動させる。チェックだけではPDFを削除・移動・改変しない。手動入力と同一の安全なリネームバッチ・Undoを使う。

DnDはフォルダ直下のみを読み込み、複数フォルダ・ファイル単体を拒否する。未反映変更がある場合は既存の破棄確認を行い、キャンセル時には元の状態を保つ。DnD利用不能時も「フォルダを選ぶ」を使用できる。TkDNDをPyInstaller onefileへ同梱する。

「不要」割当は表示順で、既存ファイル名・手動変更先・他のチェック済みファイル名を大文字小文字を無視して予約する。チェック前の入力をPDF固有の状態として保持し、解除時に戻す。画面外のカードも状態を保持するが、表示部品や画像は可視範囲だけに維持する。実行直前は既存の `rename_core` による再検証とロールバックを使う。

Tab/Shift+Tabはチェック済みの編集不可欄を飛ばし、画面外の次の欄も表示してフォーカスする。プレビューが開いている場合のみその内容を1ページ目・100% fitへ切り替え、ウインドウをliftせず入力フォーカスを奪わない。Latest Jobで旧結果を拒否する。プレビューを閉じているときは自動で開かない。

400/800件の仮想表示、サイズ切替、名前入力、rename/Undo、PDFium排他、ページ数・容量、再読み込みを回帰対象とする。2026-12-31、自動回帰・800件合成PDF計測・R2実配布ZIP（SHA-256: `b213070cf15a96a8948a900454724ddc51bd6e840ee9db63db0469a9c76a156d` / EXE SHA-256: `d4959b8eb3a7a82f104db649ce90fefec6e381c2d71e58f02bb29e672d8f3948`）の照合に加え、菊田本人のWindows実機操作確認でHuman Review PASSとなり正式出荷および1,480円への価格改定を承認済み。
## 目的

フォルダ内のPDFを1件ずつ開かなくても、1ページ目のサムネイルを俯瞰しながら、その場でPDFごとのファイル名を変更できるようにする。

内容確認のためだけに繰り返している次の往復をなくす。

```text
PDFを開く
↓
何の書類か確認する
↓
閉じる
↓
エクスプローラーへ戻る
↓
名前を変更する
```

本アプリでは次の最短経路に変える。

```text
フォルダを選ぶ
↓
PDFをサムネイルで俯瞰する
↓
見ながら名前を入力する
↓
変更分だけ一括反映する
```

## 対象ユーザー

- 不動産実務で大量のPDF資料を整理する人
- スキャンやダウンロード後の連番ファイル名を整理する人
- 契約書、重要事項説明書、登記、管理規約、図面などを扱う人
- PDFを開く回数そのものを減らしたい人

## 解決する困りごと

- 中身の分からないPDF名が大量に並ぶ
- 名前を付けるためだけにPDFビューアを何度も開閉する
- PDFビューアとエクスプローラーを往復する
- 変更対象を取り違える
- 一括リネーム途中の衝突や失敗でファイル名が崩れる

## 既存アプリとの役割分離

`DAKE_PDF_Rename` は、複数PDFのファイル名の前後へ同じ任意テキストを一括追加するアプリです。

本アプリは、PDFの内容をサムネイルで確認し、PDFごとに異なる意味のある名前を付けるアプリです。

目的と操作が異なるため、統合・置換しません。

## v1の主機能

- 選択フォルダ直下のPDF一覧
- 1ページ目サムネイル
- サムネイルカードによる俯瞰表示
- 各PDFの新しいファイル名入力
- `.pdf` 拡張子の固定表示
- 変更待ちカードの薄青表示
- 変更待ち件数の表示
- 表示サイズ `小 / 標準 / 大`
- サムネイルクリックによる1ページ目の大プレビュー
- 変更分だけの一括安全リネーム
- 直前の一括変更を1回だけ元に戻す

## 使い方の要点

1. `フォルダを選ぶ` を押す。
2. フォルダ直下のPDFカードが先に表示され、サムネイルが順次入る。
3. サムネイルを見ながらカード下の名前欄を編集する。
4. `名前変更を反映 n` を押す。
5. 事前検証と確認後に、変更待ちのPDFだけ名前を変更する。

## UI絶対条件

### ヘッダー

- 機能タイトルと機能説明を横並びにする。
- 機能タイトル: `PDFを見ながら名前を変える`
- 機能説明: `フォルダ内のPDFをサムネイルで一覧表示し、その場で名前を変更します。`
- ヘッダーに `シンプルそれDAKEシリーズ` を表示しない。
- タイトルと説明を意図なく縦積みにしない。
- ブランド用の帯、ロゴ、余計な上段を追加しない。
- Windows表示倍率100%、125%、150%で重なり・折返し・欠けを確認する。

### ブランド表記

`シンプルそれDAKEシリーズ` はフッターにのみ表示します。

### ツールバー

- `フォルダを選ぶ`
- `リフレッシュ`（現在のフォルダ選択を解除し、起動直後の状態へ戻す）
- `再読み込み`（現在選択中の同一フォルダを再スキャンする）
- 選択フォルダのパス
- `表示サイズ 小 / 標準 / 大 / 特大`
- `変更を元に戻す`
- `名前変更を反映 n`

主ボタンは `名前変更を反映 n` とし、変更待ちが0件の場合は無効にします。

### カード

各カードには最低限、次を表示します。

- 1ページ目サムネイル
- PDFのページ数と実ファイル容量（例: `24ページ ｜ 3.8 MB`）
- 元ファイル名
- 新ファイル名入力欄
- 編集できない `.pdf`

長いファイル名でカード幅を広げません。入力欄は横スクロールを許可します。

容量は実ファイルのバイト数から、B / KB / MB / GBの1024基準で整形します。BとKBは整数、MBとGBは小数1桁で表示します。ページ数取得前は `ページ数確認中…`、取得できない場合は `ページ数不明` とし、いずれの場合も取得済みの容量は表示します。ページ数取得のために全ページをレンダリングせず、1ページ目サムネイルと同じPDF open結果を利用します。

変更待ちカードだけ背景または枠を薄青にし、未変更カードは静かな白背景とします。

### ステータス

同時に必要な情報を1行へ整理します。

例:

```text
PDF 48件 ｜ サムネイル処理 32/48（失敗2）｜ 変更待ち3件
```

PDF件数はscanで検出・snapshot取得できたカード総数、サムネイル処理数は成功と失敗を合わせた完了数、失敗数はサムネイルを生成できなかったカード数とします。失敗カードも一覧・名前入力・ページ数/容量表示を可能な範囲で維持します。入力開始によってサムネイル進捗が消えないようにします。処理中、完了、エラーは明確に分けます。

名前変更とUndoの成功時は、通常の件数・サムネイル進捗とは別の非モーダル表示領域へ、`THEME["success"]` を使った太字の `✓ 完了` メッセージを表示します。サムネイル進捗更新では消さず、次の編集、フォルダ選択、リフレッシュ、再読み込み、Undo開始または次の名前変更開始で消します。

### フッター

必須表示:

- `シンプルそれDAKEシリーズ / 止まらない、迷わない、すぐ終わる。`
- `戸建買取査定` リンク
- `Instagram` リンク
- コピーライトは `../../00_core/DAKE_COMMON_SPEC.md` の正式フッターを参照し、UI_TEXTで一元管理する。次回実装・再ビルド・再出荷で適合を確認する。今回、既存exeは未改修・未検証。

広幅時は左右2ブロック、狭幅時は中央寄せ2段構成を許可します。思想タイトルとキャッチコピーは途中改行しません。

### 共通アイコン

DAKE共通アイコン `02_assets/dake_icon.ico` を使用します。

- 開発時のウインドウアイコン
- exeアイコン
- Windowsタスクバー
- PyInstallerの `--icon`
- onefile実行時の `--add-data`

で同じアイコンを確認します。

## 一覧・表示動作

- 対象は選択フォルダ直下の `.pdf` のみです。
- サブフォルダは再帰しません。
- 初期順序はファイル名の昇順です。
- PDFカード枠とファイル名を先に表示し、全サムネイル完成を待ちません。
- 見えている範囲を優先してサムネイルを生成します。
- 起動直後のCanvas resizeがカード0件の状態で完了していても、追加した全PDFを論理一覧へ登録します。列数が同じ追加batchも論理長へ反映し、visible-firstは確定した論理座標で計算します。v1.0.2修正候補では全件gridではなく、可視範囲と上下1行の表示部品を再利用します。
- 1ファイルのプレビュー失敗で一覧全体を失敗にしません。
- 暗号化PDF、破損PDF、0ページPDFなどは、そのカードだけ `プレビューできません` とし、可能なら名前入力は維持します。
- 表示サイズを切り替えても、入力中の名前、変更待ち状態、スクロール位置を不用意に失いません。
- `特大` は内容確認を優先した表示とし、低解像度の「大」画像を単純拡大しません。thumbnail base imageを特大表示に耐える最大解像度で1回生成し、小・標準・大・特大はそこから縮小します。
- 表示サイズ切替だけで、全PDFをPDFiumから再レンダリングし直しません。キャッシュ画像から派生するか、旧世代の未開始ジョブを破棄します。
- リフレッシュでは同じフォルダを再読込せず、破棄確認後に古いジョブ、カード、Undo履歴、大プレビューを破棄してフォルダ未選択の初期状態へ戻します。
- 再読み込みはフォルダ選択中だけ有効にし、フォルダ選択ダイアログを開かず、現在選択中の同一フォルダをファイル名昇順で再スキャンします。
- 再読み込みでは現在のカード、入力中の名前、変更待ち状態、Undo履歴、大プレビュー、古いscan/render/preview jobと旧generation結果を破棄します。選択フォルダと表示サイズは維持し、スクロール位置は先頭へ戻します。
- 再読み込みを連打しても未開始scan/render jobを蓄積せず、名前変更またはUndoの処理中は再読み込みできません。

## 大プレビュー

- サムネイルクリックで1ページ目を大きく表示します。
- 初期表示はプレビューウインドウへ収まるfit表示を100%とします。
- プレビュー上のマウスホイールで50%から300%まで段階的に拡大・縮小し、現在倍率を表示します。イベントはプレビュー内で消費し、本体一覧をスクロールしません。
- 拡大縮小は可能な限りマウスカーソル位置を基準にし、拡大後は左ドラッグでパンできます。
- fit表示より大きい表示でも文字や線を実用的に確認できる高解像度base imageをworkerで生成します。base解像度が不足するときだけdebounceしたLatest Jobで再renderし、ホイール連打で未開始jobを蓄積しません。
- プレビューを開いたまま別カードへ切り替えた場合と、閉じて開き直した場合はzoomとpanをfitへ戻し、古いPDFまたは古いgenerationの結果を適用しません。
- fit状態のwindow resizeは新しい表示領域へ追従し、明示的なzoom中は倍率を不用意にresetしません。
- 外部PDFビューアを主経路にしません。
- 新しいカードを選択した後に、古いプレビュー結果を表示しません。
- 大プレビューには Latest Job / generation 管理を適用できます。
- v1では全文閲覧・ページ送り・本文検索を実装しません。

## 名前入力

- 入力欄には拡張子を含まないファイル名本体だけを入れます。
- `.pdf` は固定表示し、編集対象にしません。
- Tabで次の入力欄へ自然に移動できるようにします。
- 入力しただけでは実ファイルを変更しません。
- 末尾へ `.pdf` を入力した場合は、二重拡張子にせず、入力不要であることを分かる形で扱います。
- 入力値の末尾空白や末尾ピリオドを黙って削除して成功扱いにしません。

## 未反映変更の保護

変更待ちが1件以上ある状態で次を行う場合は、破棄確認を出します。

- 別フォルダを選ぶ
- リフレッシュする
- 再読み込みする
- アプリを閉じる

表示サイズの変更では確認を出さず、入力を保持します。

## 名前変更安全仕様

### 反映前

変更対象全件を先に検証し、1件でも問題があればファイル操作を開始しません。

検証対象:

- 空欄
- Windows禁止文字 `< > : " / \\ | ? *`
- 制御文字
- 末尾ピリオド
- 末尾空白
- Windows予約名
- `CON.txt` や `LPT1.memo` のように予約名へ拡張相当文字列を付けた名前
- 大文字小文字を無視した重複
- 変更対象外ファイルとの衝突
- ファイル名要素の長さ
- 元ファイルの消失
- 読み込み後に元ファイルが外部で差し替え・変更されていないか

大文字小文字だけの変更は、衝突として誤拒否せず、安全に処理します。

### 反映中

- 一時名を挟む2段階リネームを使います。
- `A.pdf → B.pdf`、`B.pdf → A.pdf` の入れ替えに対応します。
- 3件以上の循環変更にも対応します。
- 同名ファイルを上書きしません。
- 処理途中で失敗した場合は、可能な範囲で全件を元名へロールバックします。
- 一時名は対象フォルダ内で衝突しないことを保証します。
- PDFレンダラーが対象ファイルを開いている状態でリネームを開始しません。未開始の古いレンダージョブを止め、進行中のファイルハンドルが閉じたことを確認してから処理します。
- リネームとUndoはUIスレッドで長時間実行しません。
- 書き込み開始後は中途半端なキャンセルを許可せず、完了またはロールバックまで進めます。

### 反映後

- カードのパスと元ファイル名を差分更新します。
- サムネイルを全部作り直しません。
- その場のカード配置を不用意に並び替えません。再度フォルダを選択した場合は、初期順序の規則で一覧を作り直します。
- 直前の一括変更だけUndo可能にします。

## Undo仕様

- 直前の成功した一括変更だけ1回戻せます。
- Undo前にも、元の名前へ戻せるか全件を事前検証します。
- 外部で同名ファイルが作られていた場合は上書きせず、Undoを開始しません。
- Undoも2段階リネームとロールバックを使用します。
- Undo成功後はUndo履歴を消します。
- 新しい一括変更を行った場合は、以前のUndo履歴を置き換えます。
- フォルダ変更、リフレッシュまたは再読み込みでUndo履歴を破棄します。

## 応答性・ジョブ管理

DAKE原則:

```text
処理は止まってもいい
UIは止めるな
応答なしは敗北
```

実装条件:

- 起動直後に重いPDFライブラリ処理を同期実行しません。
- フォルダ読み込み後、ユーザーへ0.1〜0.2秒程度で状態変化を返します。
- PDFレンダリングをUIスレッドで行いません。
- workerからTk WidgetやStringVarを直接操作しません。
- worker → queue → after → UI thread の責務を守ります。
- worker数を入力件数に比例させません。
- フォルダ変更・リフレッシュ・再読み込み・表示サイズ変更で古くなった未開始ジョブを蓄積しません。
- 古いgenerationの結果をUIへ反映しません。
- 終了時にworker、executor、pending job、after、timerを停止します。
- `bind_all` は使わず、このアプリのroot配下だけでマウスホイールを一覧Canvasへルーティングします。Canvas背景、カード、サムネイル、元ファイル名、名前入力欄の上で縦スクロールでき、大プレビューでは本一覧を動かしません。

合理的なv1基準:

- 48件: 実利用の中心。画面・入力・反映まで快適であること。
- 100件・400件: UIが固まらず末尾まで作業できること。件数制限は設けない。400件の小／標準／大／特大、先頭／中間／末尾、読み込み中／完了後、幅900／1180／1920、倍率100／125／150%相当を回帰対象とする。
- 300件: ストレス試験。時間がかかっても暴走・無限増加・操作不能を起こさないこと。
- 500件対応はv1の出荷条件にしません。

## 設定・ログ・保存方針

- 設定画面: 作らない
- 設定保存: v1では原則なし
- 通常ログ: 作らない
- Undo履歴: メモリ上の直前1回のみ
- PDF内容: 変更しない
- ネットワーク通信: しない
- 一時ファイル: リネーム処理中だけ対象フォルダ内に作り、正常終了またはロールバック後に残さない

永続トランザクションジャーナルはv1では実装しません。処理開始前検証、短時間の2段階リネーム、処理内ロールバックを採用します。

## 対応形式・非対応形式

- 対応入力: 選択フォルダ直下のPDF
- 対応出力: 同じPDFの新しいファイル名
- PDF本文: 変更しない
- サブフォルダ: 非対応
- PDF以外: 一覧・変更対象外

## v1でやらないこと

- AI自動命名
- OCR自動命名
- PDF本文検索
- ページ送りを含むPDFビューア化
- フォルダ自動分類
- サブフォルダ再帰
- PDF編集
- PDF結合・分割
- ファイル移動
- クラウド同期
- OpenAI API
- タグ管理
- 複雑な一括命名ルール
- 永続トランザクションジャーナル

## 技術方針

- Python
- Tkinter
- Pillow
- pypdfium2 / PDFiumを第一候補とする
- 固定worker、queue、after、generation管理
- PyInstaller onefile / noconsole
- インターネット接続不要

PDFレンダリングライブラリの採用・配布時は、現行ライセンスとPyInstaller同梱方法を実装時に確認します。必要な第三者ライセンス文書は正式配布物へ含めます。

## UI_TEXT

- 日本語UI文言はすべて `UI_TEXT` で一元管理します。
- `text=""` へ日本語を直接書きません。
- ボタン、見出し、説明、状態、ダイアログ、エラー、フッターを含みます。
- `APP_NAME`、`WINDOW_TITLE`、`COPYRIGHT` をファイル上部へまとめます。
- PythonファイルはUTF-8で扱います。

## 共通デザイン

- ベース背景: `#F6F7F9`
- カード背景: `#FFFFFF`
- 本文色: `#1E2430`
- 補助文字色: `#667085`
- 境界線: `#E6EAF0`
- アクセント色: `#2F6FED`
- アクセントホバー: `#2458BF`
- 変更待ち背景: `#EAF2FF`
- 変更待ち枠: `#7AA7FF`
- 完了色: `#12B76A`
- フォント: BIZ UDPGothic優先、Yu Gothic UI / Meiryoフォールバック

## テスト・完成判定

### 自動テスト

最低限、純粋な名前変更ロジックをUIから分離してテストします。

- 通常の複数変更
- 2件入れ替え
- 3件循環変更
- 大文字小文字だけの変更
- 日本語・全角・括弧を含む名前
- 空欄・禁止文字・制御文字
- 末尾ピリオド・末尾空白
- 予約名 `CON`、`CON.txt`、`LPT1.memo`
- 大文字小文字を無視した重複
- 変更対象外ファイルとの衝突
- 長すぎる名前
- 元ファイル消失
- 読み込み後の外部変更
- 処理途中の失敗を模擬したロールバック
- Undo成功
- Undo衝突時の開始前中止

### UI・操作確認

- ヘッダーがタイトル＋説明の横並び
- ヘッダーにブランド表記なし
- ブランド表記はフッターのみ
- フッターリンクとコピーライト
- 共通アイコンのウインドウ・exe・タスクバー表示
- 変更カードだけ薄青
- Tab移動
- 0件時の主ボタン無効
- 変更破棄確認
- サイズ切替で入力とスクロールを保持
- サムネイル失敗をカード単位で分離
- 100%、125%、150%表示倍率
- 初期サイズと最小サイズ

### データ件数

Codex環境では、機密情報を含まない合成PDFで0件、1件、23件、24件、25件、26件、27件、32件、47件、48件、49件、100件、300件を確認します。期待ファイル集合、scan結果、カード集合、配置済みカード、処理結果のファイル対応を比較し、27件目以降と末尾カードまで到達できることを確認します。

正常PDFだけでなく、複数ページ、画像主体、日本語・空白・長いファイル名、大文字拡張子、暗号化、破損、空ファイル、0ページ相当、走査後の削除・変更を含めます。異常PDFを24〜27番目前後へ置き、後続の正常PDFまで処理されることを確認します。

菊田の実フォルダ48件による最終確認は、人間の実機受入試験として別に行います。実フォルダへアクセスできない環境で「実データ確認済み」と報告しません。

### Windows build

Windows環境で可能な場合:

1. `build.bat` 実行
2. `dist/DakePDF_OverviewRename.exe` の生成確認
3. exe起動確認
4. 文字化け確認
5. ウインドウアイコン確認
6. タスクバーアイコン確認
7. 基本操作smoke test

実行できない項目は、未確認として明記します。

## 公開用説明の元情報

### 概要

PDFを開いて、閉じて、名前を変える。その往復をなくします。

フォルダ内のPDFを1ページ目のサムネイルで俯瞰しながら、PDFごとに新しい名前を入力し、変更分だけまとめて反映するWindows向けアプリです。

### 短い説明

PDFを開かず、見ながら名前を変える。

## DAKE_META生成用情報

```json
{
  "app_key": "dake_pdf_overview_rename",
  "display_name": "DakePDF俯瞰名前変更",
  "launcher_title": "PDF俯瞰名前変更",
  "launcher_description": "PDFを開かず、サムネイルを見ながら名前を変更します。",
  "site_title": "DakePDF俯瞰名前変更",
  "site_description": "フォルダ内のPDFをサムネイルで俯瞰しながら、PDFごとに名前を変更できるWindows向けアプリです。",
  "update_summary": "v1.0.3。フォルダD&D・不要チェック・Tabプレビュー連動を追加し、新共通フッター・品質検査へ対応。",
  "folder_name": "DAKE_PDF_OverviewRename",
  "exe_name": "DakePDF_OverviewRename.exe",
  "version": "1.0.3",
  "release_url": "https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_OverviewRename_v1.0.3",
  "app_type": "market",
  "completion_goal": "formal_release",
  "screenshot_path": "assets/screenshot.webp",
  "status": "available",
  "show_in_launcher": true,
  "show_on_site": true
}
```

## booth_product生成用情報

- 商品名: DakePDF俯瞰名前変更
- 価格案: 1480円
- 商品紹介文: PDFを開いて、閉じて、名前を変える。その往復をなくします。フォルダ内のPDFを1ページ目のサムネイルで俯瞰しながら、変更分だけを安全にまとめて反映するWindows向けアプリです。
- タグ: PDF
Windows
実務
仕事効率化
軽量
シンプル
- 商品画像: assets/booth_thumbnail.jpg
- 補助画像: assets/screenshot.jpg
- 作品ファイル: booth_ready/DakePDF_OverviewRename.zip
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_OverviewRename_v1.0.3
- BOOTH URL: https://peakheadz.booth.pm/items/8798555

## Store表示用情報

- 商品名: DakePDF俯瞰名前変更
- キャッチ: PDFを開かず、1ページ目を見ながら名前を変えます。
- 説明: フォルダ内のPDFを1ページ目のサムネイルで俯瞰しながら、PDFごとに新しい名前を入力し、変更分だけまとめて反映するWindows向けアプリです。
- 価格: 1480円
- 画像: assets/booth_thumbnail.jpg
- ダウンロード導線: Stripe決済後にprivate R2から自動ダウンロード
- サポート方針: DAKE Storeサポート方針（contact@peakheadz.com）に準拠
- Stripe Payment Link: https://buy.stripe.com/28EbJ143D5439WEgad0gw1r
- Store販売状態: stripe_ready
- purchase_delivery_method: stripe_session_private_r2
- purchase_delivery_ready: yes
- delivery_object_key: desktop/dake_pdf_overview_rename/current.zip
- Store URL: https://store.dakeapp.com/product/?id=dake_pdf_overview_rename

## 価格・販売方針

- 正式販売価格: 1480円
- Store販売: DAKE Store（Stripe決済＋private R2自動配信）一本化

## 配布・ダウンロード方針

dakeapp.com（案内）および DAKE Store（Stripe決済＋private R2自動配信）を正式販売・配布経路とします。

- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_OverviewRename_v1.0.3（タグ・履歴のみ）
- Store URL: https://store.dakeapp.com/product/?id=dake_pdf_overview_rename
- Store決済導線: https://buy.stripe.com/28EbJ143D5439WEgad0gw1r
- Store配布導線: Stripe決済後にprivate R2（`desktop/dake_pdf_overview_rename/current.zip`）から自動ダウンロード

## 免責・注意事項

- Windows向けアプリです。
- ファイル名を直接変更します。
- 大切なファイルは事前にバックアップを推奨します。
- 処理前に変更内容を確認してください。
- ご利用は自己責任でお願いいたします。
- 本ソフトウェアの無断転載・再配布を禁止します。

## 同梱ファイル方針

正式配布zip:

- `DakePDF_OverviewRename.exe`
- `README.txt`
- `注意事項.txt`
- 必要な第三者ライセンス文書

build、dist、spec、設定ファイル、個人データ、ソース一式を配布zipへ混ぜません。

## 現在地

- 正本仕様: 確定。Phase 2でも本ファイルを真の正本とする
- Phase 1技術受入: PASS。名前変更、Undo、wheel routing、リフレッシュ初期化、PDFium排他制御を維持
- Phase 1人間受入: Issue #17の開始条件として、名前変更、Undo、マウスホイール、リフレッシュを含む主要操作はPASS済み
- Phase 2自動テスト: 2026-09-02に41件成功。名前変更、Undo、wheel、リフレッシュ、PDFium mutex、出荷派生ビュー、公開画像を含む
- Phase 2合成PDF試験: 2026-09-02に1件、48件、100件、300件でPDFium描画、名前変更、Undo、内容ハッシュ維持、一時ファイル残留なし、worker停止を再確認
- Windows build: Windows 11 / Python 3.12.4 / PyInstaller 6.19.0でonefileクリーンビルド成功。`dist/DakePDF_OverviewRename.exe` の起動、48件読込、ホイール移動、リフレッシュ破棄確認、exeアイコン資源、ウインドウアイコンを確認
- 表示倍率: 100%、125%、150%を1180px / 900px幅で自動確認し、ヘッダー横並び、ツールバー、フッターの収まりは全条件PASS
- タスクバーアイコン: 直接目視は未確認。確認済みとは扱わない
- 公開画像: 一時作成した `C:\Users\Public\Documents\DAKE_synthetic_release_20260902_48` の無機密合成PDF 48件だけを使い、実アプリ画面から `assets/screenshot.webp` / `assets/screenshot.jpg` / `assets/booth_thumbnail.jpg` を作成。一時フォルダはキャプチャ後に削除済み
- 第三者ライセンス: ビルド環境の pypdfium2 5.13.0 / PDFium 153.0.7999.0（origin: pdfium-binaries）のwheelに記録されたLicense-File全19件を原文のまま `third_party_licenses/pypdfium2-5.13.0/` と配布物へ収録。コピー元とのSHA-256集合一致を確認
- 派生ビュー: `README.md`、`DAKE_META`、`release_body.md`、`booth_product.txt`、`booth_ready/` を本正本から整備。価格、GitHub Release URL、BOOTH URLを正式出荷値へ統一
- 作業開始時の公開版: `version: 1.0.1`、`price: 500円`、`status: available`。GitHub Release、BOOTH、dakeapp.com、Storeへ反映済み
- 今回出荷版: `version: 1.0.2`。固定26件上限は現行コードで再現せず、境界件数・異常PDF・末尾到達の回帰を強化し、ページ数・容量・サムネイル失敗数表示を整備する
- 公開対象: `show_in_launcher: true`、`show_on_site: true`
- v1.0.1正式出荷: PR #25/#33とIssue #27/#31で、Release、既存BOOTH商品、dakeapp.com、Store、Stripe、Cloudflare本番反映まで確認済み
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_OverviewRename_v1.0.1（v1.0.1、34,140,032バイトの配布zipを添付。SHA-256: 2b84ba6cdb14f33e5b3ecb0aa0558c24a3fa9b430a9cd3d30c1eabb3de1b7541）
- BOOTH: https://peakheadz.booth.pm/items/8798555（500円、購入可能、商品画像2点、配布zip設定を確認）
- Stripe: Product `prod_VBbAdnHXBZVPjN`、Price `price_1UBDyVHrsJubFuDOfPQGhhSM`、Payment Link `plink_1UBE1sHrsJubFuDOhzt7u8BQ` を本番モードで作成。公開Checkoutで商品名、500円、購入ボタン、メール導線を確認し、実購入は未実施
- dakeapp.com: https://dakeapp.com/apps/pdf-overview-rename/（商品名、説明、画像、GitHub Release、BOOTH、Store導線を本番表示で確認）
- Store: https://store.dakeapp.com/product/?id=dake_pdf_overview_rename（500円、`Stripe対応`、Stripe購入導線、BOOTH補助導線、商品画像を本番表示で確認）
- Cloudflare Pages: dakeapp-site / dake-store-site ともmainマージ後の本番デプロイ成功、および上記カスタムドメインの公開表示を確認
- v1.0.1更新: 同一フォルダを再スキャンする `再読み込み`、初回・追加batchのカード配置修正、非モーダルのrename/Undo成功表示、表示サイズ `特大`、大プレビューのホイールzoom・倍率表示・pan・高解像度Latest Jobを追加。既存のStripe Product / Price / Payment Linkは変更していない
- v1.0.2更新: カードへページ数と実ファイル容量を常時表示し、サムネイル処理済み数と失敗数を区別。scan時のsnapshot取得失敗を黙って欠落させず、0/1/23/24/25/26/27/32/47/48/49/100/300件と24〜27番目付近の異常PDFを回帰対象にする。ウインドウタイトルへバージョンを表示する

## Codex作業時の注意

### v1.0.2 Human Review PASS（800件・2026-09-30）

利用者がWindows実機のrc2-viewport（source caaa213fa70c0141aada4c9bf9ca073c2e780d51）を合成PDF800件で確認し、Human Review PASSと報告した。
初回順次表示、800件末尾到達、小→特大と連続サイズ切替、追加スクロールなしの表示復元、スクロール中の空白化なし、UIフリーズなし、ページ数・容量、名前入力保持、末尾付近rename/Undo、reload後全件維持を含む。
これは400件を超える実機受入結果であり、Codexの自動試験や全DPI・IME・タスクバーアイコンの確認済みを意味しない。
この受入によりHuman Review待ちのHOLDを解除し、利用者指示の正式出荷工程を進める。出荷全工程完了前に正式出荷完了としない。
正式版は候補タイトル接尾辞だけを除き、受入済みの処理・表示・rename/Undoロジックを変更しない。

### v1.0.2 rc2-viewport修正履歴

- 前回RC `31a31f3` は実機400件で空白表示・サイズ変更不良が発生しHuman Review FAIL。旧84 tests PASSを取り消さないが、実画面の正常表示を保証していなかった。その後のrc2-viewportは上記800件の実機再試験でPASS。Issue #46は全出荷工程の完了まで未完了として扱う。
- 論理的な400件の一覧と、小さい表示Frameを分離する。Canvas scrollregionは全件の論理長、表示Frameはviewport＋先読み分に制限し、全件分の巨大なnative Frameを作らない。
- サイズ変更は見ていたファイルIDと画面内相対位置を基準に復元する。再scan・再render・先頭へ強制移動しない。表示とPhotoImage適用はUIスレッド上で8ms予算の分割処理とし、予約は各1件へ集約、最新サイズを優先する。
- 全件の入力StringVar・変更待ち・snapshot・ページ数はモデル側に保持する。フォーカス中の入力部品は別PDFへ再利用せず保持し、カーソル・選択・横スクロール位置も復元する。日本語IME変換中の実機確認は別途Human Reviewで行う。
- 基準画像は各PDFにつき最大350×455 RGBの可逆圧縮データ1個。workerで圧縮し、PDF再openなしで表示サイズへ変換する。全サイズの派生キャッシュは持たず、PhotoImageは可視＋先読み部品分のみ。画面外で解放、clear／世代更新で基準画像と変数traceも解放する。400件の基準画素の非圧縮上限は約183MiB（圧縮後は内容依存）。
- サムネイル処理数は生成済み（失敗を含む）件数であり、現在画面への画像適用完了の証拠にはしない。サムネイル結果ごとの全カード入力欄更新を廃止し、変更待ち集合でstatusを更新する。
- 詳細な原因・計測・未確認事項は `tools/reports/dake_pdf_overview_rename_v102_viewport.md`。UI文言はUI_TEXT／既存定数、rename_core・PDFium mutex・preview Latest Jobは維持。

- 作業ブランチ: `codex/dake-pdf-overview-rename-v1.0.2`
- 対象: `01_apps/DAKE_PDF_OverviewRename/`
- 旧ブランチ `feature/dake-pdf-overview-rename` とDraft PR #11のコードは暫定参考であり、採用済み実装ではありません。
- 旧コードを自動でcherry-pickしません。
- 使える発想を参照してもよいですが、本正本と現行 `00_core` を優先してCodex自身で実装します。
- Issue #19の出荷順序と安全ゲートに従い、main、GitHub Release、BOOTH、dakeapp.com、Store、決済、Cloudflareを正式出荷します。
- GitHub Release、BOOTH、Stripe等のURLは作成前に推測せず、公開後の実URLだけを本正本へ書き戻します。
- 名前変更、Undo、PDFium排他、wheel、refreshの既存挙動を不要に変更しません。

<!-- social-video-studio-canonical-v1 -->

## 動画制作・素材管理の正本

動画制作・収録素材・本人採用状態・制作履歴の正本は **Social Video Studio** です。製品仕様はこのrepoの既存正本、投稿・予約・公開結果はPublisherを参照します。

Studio検索用の製品識別子：`dake_pdf_overview_rename`。

ローカルで同じ作業フォルダ配下にStudioを置き、`../../../social-video-studio/VIDEO_REGISTRY.md`、`../../../social-video-studio/registry/catalog.html`、`../../../social-video-studio/registry/videos.json` を参照してください。中央StudioのGitHub remoteは未設定のため、GitHub上の中央リンクは未設定です。製品repoへ動画や制作履歴を複製しません。
