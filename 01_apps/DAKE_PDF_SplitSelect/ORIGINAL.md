# ORIGINAL.md

## 正本宣言

このファイルは `DAKE_PDF_SplitSelect` の真の正本です。

README.md、DAKE_META、release_body.md、booth_product.txt、Store表示などは、このファイルから派生するビューです。

## 基本情報

- app_id: `dake_pdf_splitselect`
- title: DakePDF分割Select
- short_title: PDF分割Select
- category: PDF
- status: available
- version: 1.0.3
- price: 980円
- distribution: GitHub Release / BOOTH / dakeapp.com / Store
- target_platform: Windows

## 目的

PDFの必要ページだけをサムネイルや範囲入力で選び、1つのPDFとして保存できるWindows向けアプリです。

## 対象ユーザー

- Windowsで小さな実務作業を短く終わらせたい人
- DakePDF分割Select の用途に合う単機能ツールを探している人

## 解決する困りごと

PDFから必要ページだけを選んで保存します。

・PDFページ選択保存アプリ
・サムネイル選択に対応
・範囲入力にも対応
・Windows向けexe

実務の流れを、
少し静かにするための道具です。

## 主な機能

- PDFページ選択保存アプリ
- サムネイル選択に対応
- 範囲入力にも対応
- Windows向けexe

## 使い方の要点

既存ファイルに記載された範囲では、アプリを起動し、対象作業に必要な入力や選択を行って処理する。

詳細な操作手順はREADMEまたは配布zip同梱READMEを派生ビューとして参照する。

## CLI連携・外部ツール

- 使用する外部ツール: 既存ファイルに記載なし
- 同梱有無: 既存ファイルに記載なし
- PATH依存: 既存ファイルに記載なし
- エラー時の扱い: 既存ファイルに記載なし
- Codex作業時の注意: 外部ツールやCLI対応を推測で追加しない

## 対応形式・非対応形式

- 対応入力: 既存ファイルに記載なし
- 対応出力: 既存ファイルに記載なし
- 非対応: 既存ファイルに記載なし
- 注意: 対応形式は実装確認なしに断定しない

## やらないこと / 非ゴール

- 多機能化しない
- 元ファイルを勝手に削除しない
- StoreやBOOTHの情報をこのアプリ単体の機能として混ぜない

## 設定・ログ・保存方針

- 設定保存: 既存ファイルに記載なし
- ログ: 既存ファイルに記載なし
- 履歴: 既存ファイルに記載なし
- 出力先: 既存ファイルに記載なし
- 一時ファイル: 既存ファイルに記載なし

## 非破壊・上書き禁止方針

- 元ファイルを変更するか: 既存ファイルに記載なし
- 上書き保存の有無: 既存ファイルに記載なし
- バックアップ: 大切なファイルは事前バックアップを推奨
- 事故防止: ファイル操作の仕様は実装確認なしに断定しない

## メール・送信方針

該当なし

## ゲーム・遊び方 / 操作方法

該当なし

## 計算・入力項目 / 計算結果 / 免責

該当なし

## 動画・音声・変換処理

該当なし


## 公開用説明の元情報

PDFの必要ページだけをサムネイルや範囲入力で選び、1つのPDFとして保存できるWindows向けアプリです。

## README生成用情報

- 概要: PDFの必要ページだけをサムネイルや範囲入力で選び、1つのPDFとして保存できるWindows向けアプリです。
- 使い方: 既存READMEを暫定参照
- 必要なもの: Windows環境
- 注意: 初回起動時にWindowsの確認画面が表示される場合があります
- ビルド: 既存READMEまたはbuild.batを参照

## DAKE_META生成用情報

```json
{
  "app_key": "dake_pdf_splitselect",
  "display_name": "DakePDF分割Select",
  "launcher_title": "PDF分割Select",
  "launcher_description": "PDFから必要ページだけを選んで保存します。",
  "site_title": "DakePDF分割Select",
  "site_description": "PDFの必要ページだけをサムネイルや範囲入力で選び、1つのPDFとして保存できるWindows向けアプリです。",
  "update_summary": "v1.0.3: 小/標準/大/特大の4段階サムネイルと高解像度プレビューを統合し、新共通フッター・品質検査へ対応。",
  "folder_name": "DAKE_PDF_SplitSelect",
  "exe_name": "DakePDF_Split_Select.exe",
  "version": "1.0.3",
  "release_url": "https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_SplitSelect_v1.0.2",
  "screenshot_path": "assets/screenshot.webp",
  "status": "available",
  "show_in_launcher": true,
  "show_on_site": true,
  "app_type": "",
  "completion_goal": "",
  "demo_video_path": "release_artifacts/demo.mp4",
  "demo_video_url": "",
  "social_release_path": "release_artifacts/social_release.json"
}
```

## release_body生成用情報

- v1.0.2: onefile化によりEXE単体のコピー・移動・起動に対応。PDFium描画と選択・保存・CLIの操作は維持しています。
- ZIPを解凍し、DakePDF_Split_Select.exeを起動する。EXE単体のコピー・移動に対応する。第三者ライセンス文書はZIPにも同梱する。
- PDFページ選択保存アプリ
- サムネイル選択に対応
- 範囲入力にも対応
- Windows向けexe

## booth_product生成用情報

- 商品名: DakePDF分割Select
- 価格案: 980円
- 更新内容: v1.0.2ではonefileへ変更し、EXE単体で利用できます。PDFium描画・選択・保存操作は維持しています。
- 商品紹介文: PDFから必要ページだけを選んで保存します。

・PDFページ選択保存アプリ
・サムネイル選択に対応
・範囲入力にも対応
・Windows向けexe

実務の流れを、
少し静かにするための道具です。
- タグ:
  - PDF
  - Windows
  - 実務
  - ツール
  - 仕事効率化
  - 軽量
  - シンプル
- 商品画像: assets/booth_thumbnail.jpg
- 補助画像: assets/screenshot.jpg
- 作品ファイル: booth_ready/DakePDF_Split_Select.zip
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_SplitSelect_v1.0.2
- BOOTH URL: https://peakheadz.booth.pm/items/8448213

## Store表示用情報

- 商品名: DakePDF分割Select
- キャッチ: PDFの必要ページだけをサムネイルや範囲入力で選び、1つのPDFとして保存できるWindows向けアプリです。
- 説明: PDFから必要ページだけを選んで保存します。v1.0.2はonefile方式で、ZIP解凍後はEXE単体をコピー・移動して利用できます。

・PDFページ選択保存アプリ
・サムネイル選択に対応
・範囲入力にも対応
・Windows向けexe

実務の流れを、
少し静かにするための道具です。
- 価格: 980円
- 画像: assets/booth_thumbnail.jpg
- ダウンロード導線: Stripe Checkout Session検証後にprivate R2から自動ダウンロード
- サポート方針: `DAKE_STORE_OPERATION_RULE.md` に準拠
- Stripe Payment Link: https://buy.stripe.com/bJe8wP7fP2VV2uc0bf0gw1s
- payment_status: stripe_ready
- purchase_delivery_method: stripe_session_private_r2
- purchase_delivery_ready: yes
- delivery_object_key: desktop/dake_pdf_splitselect/current.zip

## 価格・販売方針

- BOOTH価格案（旧BOOTH記録）: 500円
- BOOTH URL: https://peakheadz.booth.pm/items/8448213
- Store価格: 980円
- Store販売方針: DAKE Store（Stripe決済＋private R2自動配信）一本化

## 配布・ダウンロード方針

- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_SplitSelect_v1.0.2
- BOOTH: https://peakheadz.booth.pm/items/8448213
- dakeapp.com: show_on_site=true
- Launcher: show_in_launcher=true
- Store: 未確定

## 免責・注意事項

```text
【注意事項】

・Windows向けアプリです
・ご利用は自己責任でお願いいたします
・大切なファイルは事前にバックアップを推奨します
・本ソフトウェアの無断転載・再配布を禁止します
・環境によっては起動時にWindowsの警告が表示される場合があります

PEAKHEADZ
https://peakheadz.com
```

## 同梱ファイル方針

- exe: DakePDF_Split_Select.exe（onefile。単体コピー・移動に対応）
- README.txt: あり
- 注意事項.txt: あり
- PDFium第三者ライセンス: ZIP直下のTHIRD_PARTY_NOTICES.txtとthird_party_licenses一式を同梱。EXEにも埋め込み、隣接文書を実行条件にしない
- 入れないもの: ソースコード、build、dist、spec、個人設定ファイル、APIキー、個人情報

## スクリーンショット・画像方針

- assets/screenshot.webp: あり
- assets/screenshot.jpg: あり
- assets/booth_thumbnail.jpg: あり
- Store用画像: 未確定

## 今後の改善予定

- Store掲載時の説明、価格、ダウンロード導線を決める。
- `ORIGINAL.md` からREADME / release_body / booth_productを生成・同期する仕組みを検討する。

## Codex作業時の注意

- 触ってよい: ORIGINAL.md、起動性能・リフレッシュ改善に必要な main.py / PDF処理層 / build.bat / requirements.txt / テスト / 性能レポート
- 触らない: 対象外アプリ、販売用assets、Store/Stripe決済実装。配布更新では既存商品と既存Payment Linkを維持する。
- 外部公開しない: 個人情報、APIキー、未公開メモ
- 自動操作しない: Store決済。BOOTH商品更新とGitHub Release公開は明示された出荷依頼と検証がある場合に限る。

## 起動性能方針

- 起動直後はUI表示を最優先する。pypdfium2は固定レンダーワーカー内、pypdfは保存・CLI時に遅延読み込みする。PyMuPDF / fitz / PyMuPDFb と Pillow は製品依存に含めない。
- TkinterDnDは安定性を優先し、既存のドロップ入力を維持する。
- packaged版onefileの起動速度を各10回以上実測し、個別値・中央値・p90・最速・最遅を記録する。onedirの既存値は過去比較資料に留め、今後の正式方式の候補にはしない。
- `../../00_core/DAKE_COMMON_SPEC.md` のWindows単独exe規則を継承する。PyInstaller `--onefile --noconsole` をclean環境で検証し、単独動作が成立しなければ出荷保留・原因と代案の報告とする。
- onefile候補は空の別フォルダとDesktopへEXE単体だけコピーして検証する。隣接する `_internal`、Python/PDFium DLL、ライセンスフォルダを実行条件にしない。実行時の一時展開はPyInstallerに任せる。
- 正式ZIPには `THIRD_PARTY_NOTICES.txt` とwheel由来の第三者ライセンス全件を同梱する。配布物のライセンス同梱と、実行時の隣接ファイル依存は分離する。
- PDFium版onefileを10回計測し、既存onedirの中央値0.253秒・p90 0.283秒と比較する。個別値と測定条件を記録し、過去値を新計測値として扱わない。
- 次回再ビルド・再出荷もonefileの単体コピー回帰を必須とする。候補・ZIP・仕様変更は明示的なレビュー・公開承認まで外部公開しない。
- スプラッシュやアニメーションで待ち時間をごまかさない。依存更新は目的とせず、確認した実バージョンを検証後に固定する。

## リフレッシュ正式定義

2026-10-18追記：v1.0.2のonefile出荷記録、過去onedirの計測値は履歴のまま保持する。今回実装・ビルド・成果物検証は行っていない。既存Releaseを再検証済みとせず、次回対象改修で共通フッター・UI_TEXT・メタデータを含む共通出荷ゲートを確認する。

現在の作業セッションを完全に破棄し、次のPDFをすぐ追加できる初期状態へ戻す操作とする。

- 破棄: 現在PDF、ファイル名、ページ数、サムネイルとキャッシュ、選択ページ、Shiftアンカー、範囲入力とエラー、完了状態、エラー状態、旧世代の未実行レンダー要求、追加enqueue用after、旧PDFの開いたハンドル。
- generation更新とcancel Eventで旧要求・旧結果を無効化する。実行中の1ページは完了してよいが、それ以降の旧処理は継続しない。
- documentは所有するworkerでcloseする。close制御要求を新PDFより先に処理する。終了時・worker例外時もcloseする。
- 手動指定の保存先だけ保持する。自動保存先は破棄する。出力済みファイルは削除しない。
- UIはファイル名「未選択」、ページ数初期表示、選択0、範囲空、サムネイル空、ステータス「未選択」、PDF追加案内へ戻す。
- 保存中のキャンセルは今回の対象外とし、既存の保存保護を維持する。

## サムネイル生成方針

- 全ページ先行生成は禁止。現在見えているページを高優先度で、前後の近接ページ・最小限の先読みを低優先度で生成する。
- スクロール時は現在必要なページを追加要求し、不要な待機要求を破棄する。大量PDFでも全ページ生成を待たない。
- サムネイル寸法から倍率を求め、縦横比を維持して必要寸法へ直接レンダーする。
- PDF処理は固定worker、UI反映はqueue / afterでmain threadへ戻す。

## 準備完了の意味

PDF基本情報取得済み、現在画面に必要なサムネイル表示済み、UI操作可能の3条件で準備完了とする。
全ページサムネイル生成完了は条件にしない。近接ページ先読みは準備完了後も行ってよい。

## キャッシュ方針

- 全ページの画像を永続保持しない。LRU上限の初期値を96ページとし、実測で調整できる。
- キャッシュヒットは最近使用扱いにする。evict後は必要になれば再生成可能とする。
- キャッシュ破棄は選択状態・ページ番号・範囲指定に影響しない。

## 互換性と検証

- 既存のmerged / single保存、Shift選択、範囲入力、完了ダイアログ、保存フォルダopenを維持する。元PDFは変更しない。
- --from-shimarisu の inputs / pages / output / silent、および既存exit code (成功0・失敗1) を維持する。
- 3 / 30 / 100 / 300ページ、途中refresh・即別PDF・元PDF rename/move、LRU再生成、保存後SHA-256不変を検証する。
- packaged版とDPI確認状況、未確認項目、PDFium wheel由来の第三者ライセンス照合結果を docs/PERFORMANCE_REFRESH_REPORT.md に記録する。未確認をPASSにしない。

## Phase 2: ページ目視判別（2026-10-22）

- UXは「一覧で探す。大きく見て判断する。一覧で選ぶ。」とする。
- 一覧は小・標準・大・特大の4段階。標準を初期値とし、列数を自動調整する。サイズ変更でも選択、Shiftアンカー、範囲入力、閲覧ページ付近の位置を保持する。
- 表示サイズに適した実解像度でPDFiumレンダーする。可視ページと最小限の近接ページのみ要求し、全ページの再生成は禁止する。LRUは96ページを基準に画像メモリにも上限を設ける。
- 左クリックは選択切替、Shift＋左クリックは既存の範囲選択。Ctrl＋左クリックと右クリックは対象ページの同じプレビューを開く。背景では何もしない。
- プレビューは再利用する非モーダル別ウインドウ1つのみ。ページ番号を表示し、初期fitを100%としてホイールで50〜300%までカーソル基準に拡縮、左ドラッグで移動する。Esc／×で閉じ、リサイズに追従する。
- プレビューの最大ウインドウ寸法は画面内かつ1400×1000、レンダー上限は12MPとする。300%でもこの寸法の必要画素数を満たす設定とし、解像度制限で表示倍率が偽られないようにする。
- プレビューは閲覧専用とし、選択・解除操作を設けない。開閉や拡縮で選択集合、範囲入力、Shiftアンカー、保存先、出力設定、元PDFを変更しない。
- 高解像度プレビューも既存PDFium workerで処理する。文書generation、サムネイル要求IDと寸法、プレビュー要求IDとページを識別し、古い結果を破棄する。ホイールはdebounceし、最新要求を優先する。Tk操作はmain threadに限定する。
- F5とPDF切替はプレビューを閉じ、旧要求を無効化し、worker上で旧PDFをcloseする。プレビューだけ閉じる場合は一覧の作業状態を保持する。通常終了と保存中保護は既存仕様を維持する。
- 新規依存は原則追加しない。PyMuPDF／fitzを復活させない。起動時にプレビュー用の重い処理を行わない。
- 共通テーマ、共通アイコン、UI_TEXT管理、onefile単体起動、19件の第三者ライセンス文書を維持する。共通フッターは現行DAKE_COMMON_SPECに従う。
- clean onefile候補で回帰し、起動10回、3／30／100／300ページ、メモリ、キャッシュ、ライフサイクルを docs/VISUAL_INSPECTION_REPORT.md に記録する。実操作未確認はHuman Reviewとして明示する。
- 今回は新規ブランチのOPEN PRまで。正式版番号・既存出荷レポート・本番配布物・公開先を変更しない。

## 派生物一覧

- README.md: GitHub公開用ビュー
- DAKE_META: README内の機械利用ビュー
- release_body.md: GitHub Release用ビュー
- booth_product.txt: BOOTH登録用ビュー
- booth_ready/booth_product.txt: BOOTH登録時の実使用ビュー（優先参照: booth_ready/booth_product.txt）
- Store: ORIGINAL由来のgeneratedを読む販売ビュー。Store専用正本は作らない。

## 参照した既存ファイル

- `README.md`
- `release_body.md`
- `booth_product.txt`
- `booth_ready/booth_product.txt`
- `booth_ready/README.txt`
- `booth_ready/注意事項.txt`
- `assets/screenshot.webp`
- `assets/booth_thumbnail.jpg`

## 配布zip同梱README参考

```text
DakePDF分割Select

PDFから必要ページだけを選んで保存します。

主な特徴：
・PDFページ選択保存アプリ
・サムネイル選択に対応
・範囲入力にも対応
・Windows向けexe

...
```

<!-- social-video-studio-canonical-v1 -->

## 動画制作・素材管理の正本

動画制作・収録素材・本人採用状態・制作履歴の正本は **Social Video Studio** です。製品仕様はこのrepoの既存正本、投稿・予約・公開結果はPublisherを参照します。

Studio検索用の製品識別子：`dake_pdf_split_select`。

ローカルで同じ作業フォルダ配下にStudioを置き、`../../../social-video-studio/VIDEO_REGISTRY.md`、`../../../social-video-studio/registry/catalog.html`、`../../../social-video-studio/registry/videos.json` を参照してください。中央StudioのGitHub remoteは未設定のため、GitHub上の中央リンクは未設定です。製品repoへ動画や制作履歴を複製しません。
