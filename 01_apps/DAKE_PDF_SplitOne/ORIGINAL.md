# ORIGINAL.md

## 正本宣言

このファイルは `DAKE_PDF_SplitOne` の真の正本です。

README.md、DAKE_META、release_body.md、booth_product.txt、Store表示などは、このファイルから派生するビューです。

## 基本情報

- app_id: `dake_pdf_splitone`
- title: DakePDF分割One
- short_title: PDF分割One
- category: PDF
- status: available
- version: 1.0.2
- price: 500円
- distribution: Store / BOOTH / dakeapp.com（GitHub Releaseはタグ・履歴のみ）
- target_platform: Windows

## 目的

PDFを1ファイル追加すると、全ページを1枚ずつのPDFへ自動分割できるWindows向けアプリです。

## 対象ユーザー

- Windowsで小さな実務作業を短く終わらせたい人
- DakePDF分割One の用途に合う単機能ツールを探している人

## 解決する困りごと

PDFを全ページ1枚ずつに自動分割します。

・PDF全ページ分割アプリ
・1ページずつ自動保存
・ドラッグ＆ドロップ対応
・Windows向けexe

実務の流れを、
少し静かにするための道具です。

## 主な機能

- PDF全ページ分割アプリ
- 1ページずつ自動保存
- ドラッグ＆ドロップ対応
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

- 設定保存: 手動指定した保存先を設定ファイルへ保持する
- ログ: 既存ファイルに記載なし
- 履歴: 既存ファイルに記載なし
- 出力先: 保存先直下へ `元ファイル名_split` を作る。既に存在する場合は `_2`、`_3` のように空いている名前を選ぶ
- 一時ファイル: job固有のwork folderへ書き、成功時だけ正式出力フォルダへ確定する。中止・エラー時は削除する

## 非破壊・上書き禁止方針

- 元ファイルを変更するか: 変更しない
- 上書き保存の有無: 既存成果物を上書き・削除しない
- 既存出力: `元ファイル名_split` の内容には触れず、別の正式出力フォルダを作る
- 処理途中: 正式出力へ半端なPDFを残さない
- バックアップ: 大切なファイルは事前バックアップを推奨
- 事故防止: 既に正常完了した出力は、リフレッシュ・中止・再実行でも削除しない

## 起動方針

- UI表示を最優先する
- GUI通常起動では、GUI起動前に `pypdf` をimportしない
- `pypdf` はPDF投入後のworker、またはCLI実行時まで遅延読み込みする
- 次回改修・再ビルド・再出荷では `../../00_core/DAKE_COMMON_SPEC.md` のWindows単独exe規則を継承し、onefileの起動・DnD・CLI・分割を検証する
- 起動高速化は単独exeのまま行う。onedirを今後の正式候補にせず、単独動作を満たせなければ出荷を保留して原因・代案を報告する
- スプラッシュなど、見かけだけで起動速度をごまかす仕組みは使わない

## リフレッシュ / 中止

リフレッシュとは、現在の分割セッションを無効化し、次のPDFをすぐ受け付けられる初期状態へ戻すことです。

- 通常時のボタン表示は `リフレッシュ`、分割処理中は `中止` としてよい
- F5もリフレッシュと同じ意味とし、処理中は中止として扱う
- リフレッシュ / 中止時は現在PDF、現在output表示、progress、error、complete状態を解除する
- 現在jobへcancelを送り、generationを更新する
- 旧jobのloaded、progress、done、errorイベントはUIへ反映しない
- 旧jobの完了ダイアログやExplorer openを発生させない
- 旧jobの部分出力はjob固有の一時フォルダごと削除する
- UIは次のPDFを即時受付可能な初期状態へ戻す
- 手動指定した保存先は保持する
- 既に正常完了した出力は絶対に削除しない
- アプリ終了時も現在jobへcancelを送り、UIを長時間固めない範囲でcleanupを完了させる

## 分割jobと出力確定

- 各jobに一意なgenerationと `threading.Event` のcancel tokenを持たせる
- cancelは最低でもページ処理前、書き込み前、次ページへ進む前に確認する
- 中止は正常な操作として扱い、エラーダイアログを表示しない
- 保存先内のjob固有work folderで全ページを生成する
- 全ページ成功後にだけ、空いている正式出力フォルダ名へ同一filesystem内renameを行う
- 成功・中止・エラーの各経路でwork folderを残さない

## メール・送信方針

該当なし

## ゲーム・遊び方 / 操作方法

該当なし

## 計算・入力項目 / 計算結果 / 免責

該当なし

## 動画・音声・変換処理

該当なし


## 公開用説明の元情報

PDFを1ファイル追加すると、全ページを1枚ずつのPDFへ自動分割できるWindows向けアプリです。

## README生成用情報

- 概要: PDFを1ファイル追加すると、全ページを1枚ずつのPDFへ自動分割できるWindows向けアプリです。
- 使い方: 既存READMEを暫定参照
- 必要なもの: Windows環境
- 注意: 初回起動時にWindowsの確認画面が表示される場合があります
- ビルド: 既存READMEまたはbuild.batを参照

## DAKE_META生成用情報

```json
{
  "app_key": "dake_pdf_splitone",
  "display_name": "DakePDF分割One",
  "launcher_title": "PDF分割One",
  "launcher_description": "PDFを全ページ1枚ずつに自動分割します。",
  "site_title": "DakePDF分割One",
  "site_description": "PDFを1ファイル追加すると、全ページを1枚ずつのPDFへ自動分割できるWindows向けアプリです。",
  "update_summary": "v1.0.2: --onefile単体exe化（dist/DakePDF_Split_One.exe）、新共通フッター・アイコン同梱・SHIMARISU CLI互換維持。",
  "folder_name": "DAKE_PDF_SplitOne",
  "exe_name": "DakePDF_Split_One.exe",
  "release_url": "https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_SplitOne_v1.0.1",
  "version": "1.0.2",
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

- PDF全ページ分割アプリ
- 1ページずつ自動保存
- ドラッグ＆ドロップ対応
- Windows向けexe
- F5で処理を中断して初期状態に戻し、Ctrl+Oで次のPDFを開けます

## booth_product生成用情報

- 商品名: DakePDF分割One
- 価格案: 500円
- 商品紹介文: PDFを全ページ1枚ずつに自動分割します。

・PDF全ページ分割アプリ
・1ページずつ自動保存
・ドラッグ＆ドロップ対応
・Windows向けexe
・F5で初期状態に戻し、Ctrl+Oで次のPDFを選択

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
- 作品ファイル: booth_ready/DakePDF_Split_One.zip
- 第三者ライセンス: THIRD_PARTY_NOTICES.txt と third_party_licenses/ を配布義務に従って同梱するが、実行時の隣接依存にしない。過去のonedir runtime内のライセンス文書は既存配布物の履歴として保持する
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_SplitOne_v1.0.1
- BOOTH URL: https://peakheadz.booth.pm/items/8448207

## Store表示用情報

- 商品名: DakePDF分割One
- キャッチ: PDFを1ファイル追加すると、全ページを1枚ずつのPDFへ自動分割できるWindows向けアプリです。
- 説明: PDFを全ページ1枚ずつに自動分割します。

・PDF全ページ分割アプリ
・1ページずつ自動保存
・ドラッグ＆ドロップ対応
・Windows向けexe

実務の流れを、
少し静かにするための道具です。
- 価格: 500円
- 画像: assets/booth_thumbnail.jpg
- ダウンロード導線: Stripe Checkout Session検証後にprivate R2から自動ダウンロード
- サポート方針: `DAKE_STORE_OPERATION_RULE.md` に準拠
- Stripe Payment Link: https://buy.stripe.com/28E14ndEd7cb0m47DH0gw0z
- Store販売状態: stripe_ready

## 価格・販売方針

- BOOTH価格案: 500円
- BOOTH URL: https://peakheadz.booth.pm/items/8448207
- Store価格: 500円
- Store販売方針: Stripe Payment Link + Cloudflare R2 自動配信（BOOTH並行販売）

## 配布・ダウンロード方針

- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_SplitOne_v1.0.1
- BOOTH: https://peakheadz.booth.pm/items/8448207
- dakeapp.com: show_on_site=true
- Launcher: show_in_launcher=true
- Store: store.dakeapp.com（販売ビュー。商品情報は本ファイルから生成）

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

- exe: DakePDF_Split_One.exe
- README.txt: あり
- 注意事項.txt: あり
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

- 触ってよい: ORIGINAL.md、README.md、main.py、build.bat、requirements.txt、tests、docsの必要なレビュー/レポート
- 今回変更しない: assets、release_body.md、booth_product.txt、booth_ready、Store/Stripe実装、共通出荷ツール
- 実装優先順位: 起動、cancel / generation、安全な一時出力、非破壊確定。サムネイル、fitz、LRU cacheなどSplitSelect固有構造は導入しない
- 外部公開しない: 個人情報、APIキー、未公開メモ
- 自動操作しない: BOOTH公開、Store決済、GitHub Release更新
- 正式出荷基盤: 次回は単独exe動作を検証した同じZIPをReleaseとBOOTHへ渡す。出荷ツールのonedir対応は過去互換であり、新規出荷の許可条件ではない

### 2026-10-18 共通規則への移行状態

過去のonedir採用・出荷・計測は履歴として保持する。今回変更したのは文書のみで、ビルド設定・既存exe・配布ZIPは未改修・未検証。次回対象改修で単独exe、共通フッターとUI_TEXT、メタデータを調査・修正し、共通出荷ゲートを満たしてから出荷する。

## 派生物一覧

- README.md: GitHub公開用ビュー
- DAKE_META: README内の機械利用ビュー
- release_body.md: GitHub Release用ビュー
- booth_product.txt: BOOTH登録用ビュー
- booth_ready/booth_product.txt: BOOTH登録時の実使用ビュー（優先参照: booth_ready/booth_product.txt）
- Store: 未構築。Store専用正本は作らず、ORIGINAL由来のgeneratedを読む方針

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
DakePDF分割One

PDFを全ページ1枚ずつに自動分割します。

主な特徴：
・PDF全ページ分割アプリ
・1ページずつ自動保存
・ドラッグ＆ドロップ対応
・Windows向けexe

...
```

<!-- social-video-studio-canonical-v1 -->

## 動画制作・素材管理の正本

動画制作・収録素材・本人採用状態・制作履歴の正本は **Social Video Studio** です。製品仕様はこのrepoの既存正本、投稿・予約・公開結果はPublisherを参照します。

Studio検索用の製品識別子：`dake_pdf_split_one`。

ローカルで同じ作業フォルダ配下にStudioを置き、`../../../social-video-studio/VIDEO_REGISTRY.md`、`../../../social-video-studio/registry/catalog.html`、`../../../social-video-studio/registry/videos.json` を参照してください。中央StudioのGitHub remoteは未設定のため、GitHub上の中央リンクは未設定です。製品repoへ動画や制作履歴を複製しません。
