# ORIGINAL.md

## 正本宣言

このファイルは `DAKE_PDF_Merge` の真の正本です。

README.md、DAKE_META、release_body.md、booth_product.txt、Store表示などは、このファイルから派生するビューです。

## 基本情報

- app_id: dake_pdf_merge
- title: DakePDF結合
- short_title: DakePDF結合
- category: PDF
- status: available
- version: 1.1.1
- price: 無料（BOOTH・GitHub Release無料配布／DAKE Store 500円応援購入版あり）
- distribution: GitHub Release（無料） / BOOTH（0円無料玄関口） / dakeapp.com / store.dakeapp.com（応援購入版）
- target_platform: Windows

## 目的

追加したPDFを画面上で並べ替え、表示順どおりに1つのPDFへ結合できるWindows向けアプリです。

## 対象ユーザー

既存ファイルに明示なし

## 解決する困りごと

- READMEメタ情報とRelease本文を整備。スクリーンショットをassets/screenshot.webpに作成。
- 追加したPDFを画面上で並べ替え、表示順どおりに1つのPDFへ結合できるWindows向けアプリです。

## 主な機能

- PDF結合アプリ
- 複数PDFの追加に対応
- ドラッグ並べ替え対応
- Windows向けexe

## 使い方の要点

既存ファイルに記載なし

## CLI連携・外部ツール

- 使用する外部ツール: SHIMARISU CLI, CLI
- 同梱有無: 既存ファイルに記載なし
- PATH依存: 既存ファイルに記載なし
- エラー時の扱い: 既存ファイルに記載なし
- Codex作業時の注意: CLIや外部ツール情報を追加する場合は、README等の派生ビューだけでなくこのORIGINALへ戻す。

## 対応形式・非対応形式

- 対応入力: 既存ファイル内の関連語: PDF
- 対応出力: 既存ファイルに記載なし
- 非対応: 既存ファイルに記載なし
- 注意: 形式を推測で追加しない。既存READMEまたは実装確認後に更新する。

## やらないこと / 非ゴール

- 本ソフトウェアの無断転載・再配布を禁止します

## 設定・ログ・保存方針

- 設定ファイル: `dake_pdf_merge_config.json`
- `--output` 未指定時は最初のPDFと同じフォルダへ `merged_YYYYMMDD_HHMMSS.pdf` として保存します。

## 非破壊・上書き禁止方針

- 大切なファイルは事前にバックアップを推奨します

## 公開用説明の元情報

- display_name: DakePDF結合
- site_title: DakePDF結合
- site_description: 追加したPDFを画面上で並べ替え、表示順どおりに1つのPDFへ結合できるWindows向けアプリです。
- launcher_description: 複数PDFを並べ替えて1つに結合します。
- update_summary: 起動ウインドウを画面サイズへ最適化し、保存処理を原子的保存へ変更。高速なPDF追加・並び替え・CLI互換性を維持した品質改善版。
- BOOTH紹介文: 複数PDFを並べ替えて1つに結合します。

・PDF結合アプリ
・複数PDFの追加に対応
・ドラッグ並べ替え対応
・小型画面への表示最適化・保存安全性を改善
・Windows向けexe

実務の流れを、
少し静かにするための道具です。

## README生成用情報

- 概要: 追加したPDFを画面上で並べ替え、表示順どおりに1つのPDFへ結合できるWindows向けアプリです。
- 使い方: 既存ファイルに記載なし
- 必要なもの: Windows環境
- 注意: READMEへ出す内容は公開可能な情報に限定する。
- ビルド: 既存READMEまたはbuild.batを参照。

## DAKE_META生成用情報

```json
{
  "app_key": "dake_pdf_merge",
  "version": "1.1.1",
  "display_name": "DakePDF結合",
  "launcher_title": "PDF結合",
  "launcher_description": "複数PDFを並べ替えて1つに結合します。",
  "site_title": "DakePDF結合",
  "site_description": "追加したPDFを画面上で並べ替え、表示順どおりに1つのPDFへ結合できるWindows向けアプリです。",
  "update_summary": "v1.1.1: 無料看板アプリとしてフッター左端に「すべてのDAKE」恒久リンク（/go/all/?app=dake_pdf_merge）を追加し、THIRD_PARTY_NOTICES表記とBOOTH無料配布ZIP構成を整理。",
  "folder_name": "DAKE_PDF_Merge",
  "exe_name": "DakePDF_Merge.exe",
  "release_url": "https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_Merge_v1.1.1",
  "screenshot_path": "assets/screenshot.webp",
  "status": "available",
  "show_in_launcher": true,
  "show_on_site": true,
  "demo_video_path": "release_artifacts/demo.mp4",
  "demo_video_url": "",
  "social_release_path": "release_artifacts/social_release.json"
}
```

## release_body生成用情報

# DakePDF結合 v1.1.1

- 複数のPDFを画面上でサムネイル確認・ドラッグ並べ替えし、そのまま1つのPDFへ結合できるWindows向け無料アプリです。
- v1.1.1: 無料看板アプリとしてフッター左端に「すべてのDAKE」リンクを追加し、同梱ライセンス表記を修正しました。
- インストール不要（単体exe）・完全ローカル処理で動作します。

## 関連リンク・ご案内

- 製品ページ（使い方・画面イメージ）: https://dakeapp.com/apps/pdf-merge/
- 応援購入版（500円・無料版と同一機能）: https://store.dakeapp.com/product/?id=dake_pdf_merge
- DAKE 書類整理パック（2,980円・10本収録）: https://store.dakeapp.com/product/?id=DAKE_Pack_Document
- しまりすくん v2.0（7,980円・買い切り）: https://shimarisu.dakeapp.com/
- 選び方ガイド: https://dakeapp.com/guide/

## booth_product生成用情報

- 商品名: DakePDF結合（無料版）
- 価格案: 0円
- 商品紹介文: 追加したPDFを画面上で並べ替え、表示順どおりに1つのPDFへ結合できるWindows向け無料アプリです。

・完全無料（0円）・インストール不要の単体exe
・複数PDFの追加とドラッグ＆ドロップ並べ替えに対応
・サムネイルサイズ4段階切替・高解像度プレビュー対応
・完全ローカル処理（PDFを外部サーバーへ送信しません）
・最新バージョン: v1.1.1

▼ 他のPDF・書類整理アプリ（すべて見る）
https://dakeapp.com/go/booth/?pos=item

▼ お得なパック・有料ツール一覧（DAKE Store）
https://dakeapp.com/go/booth/?pos=item_store
- タグ: PDF
Windows
実務
ツール
仕事効率化
軽量
シンプル
- 商品画像: assets/booth_thumbnail.jpg
- 補助画像: assets/screenshot.jpg
- 作品ファイル: booth_ready/DakePDF_Merge.zip
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_Merge_v1.1.1
- BOOTH URL: https://peakheadz.booth.pm/items/8448196

## Store表示用情報

- 商品名: DakePDF結合（応援購入版）
- キャッチ: 追加したPDFを画面上で並べ替え、表示順どおりに1つのPDFへ結合できるWindows向けアプリ（応援購入版）。
- 説明: ※アプリ本体は無料配布版と同一機能です。開発の継続を応援していただける方向けのサポーター購入枠です。

複数PDFを並べ替えて1つに結合します。
・PDF結合アプリ
・複数PDFの追加に対応
・ドラッグ並べ替え対応
・小型画面への表示最適化・保存安全性を改善
・Windows向けexe

無料配布版は dakeapp.com からそのままダウンロードできます。
- 価格: 500円
- 画像: assets/booth_thumbnail.jpg（存在: あり）
- ダウンロード導線: 未確定
- サポート方針: 既存ファイルに記載なし
- Stripe Payment Link: https://buy.stripe.com/9B6fZh0Rr2VV6Ksf690gw01
- Store販売状態: stripe_ready

## 価格・販売方針

- BOOTH価格: 0円（無料玄関口として配布）
- BOOTH URL: https://peakheadz.booth.pm/items/8448196
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_Merge_v1.1.1
- Store販売: 応援購入版 500円（Stripe決済＋R2自動配信）

## 配布・ダウンロード方針

- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_Merge_v1.1.1
- BOOTH: https://peakheadz.booth.pm/items/8448196
- BOOTH配布zip: booth_ready/DakePDF_Merge.zip
- Store配布導線: R2自動配信（`desktop/dake_pdf_merge/current.zip`）

## 免責・注意事項

- Windows向けアプリです
- 大切なファイルは事前にバックアップを推奨します
- 本ソフトウェアの無断転載・再配布を禁止します
- 環境によっては初回起動時にWindows SmartScreenの保護画面が表示される場合があります（公式サイト・公式GitHub Release・公式BOOTHページから入手したファイルであることを確認のうえ、「詳細情報」→「実行」で起動できます）

## 同梱ファイル方針

- exe: DakePDF_Merge.exe
- はじめに.txt: 固定案内ファイル（`https://dakeapp.com/go/booth/` のみ記載）
- THIRD_PARTY_NOTICES.txt および third_party_licenses/
- 入れないもの: build/、dist/、*.spec、設定ファイル、個人データ、ソース一式は正式配布zipへ混ぜない。

## スクリーンショット・画像方針

- assets/screenshot.webp: あり
- assets/screenshot.jpg: あり
- assets/booth_thumbnail.jpg: あり
- Store用画像: 未確定。既存画像を元に派生する想定。

## 操作品質方針

- DakePDF結合はDAKEシリーズの代表アプリとして、起動速度・操作応答性・並び替えの滑らかさを重要品質として扱う。
- GUIを先に操作可能な状態へし、GUI表示前の不要な初期化や重いライブラリの読み込みを避ける。ただし、遅延読み込みによってCLI・exeビルド・実行安定性を損なわない。
- 大量のPDFを扱う場合も、重いPDF処理をUI threadから分離し、固定数workerと `queue` / `after` によってTkのメインスレッドとUIを止めない。
- 並び替えなどの軽い操作では、既存カードWidgetと生成済みサムネイルを再利用し、不要なWidget再生成・PDF再読込・サムネイル再生成を行わない。
- 画面順と `self.files` の順序を常に一致させ、結合結果がユーザーの見た順序どおりになることを優先する。
- PDF単位のページ数・サムネイルキャッシュを再利用し、投入PDF数に比例してthread数を増やさない。
- 処理中・保存中・完了・エラーを明確に分け、ユーザーが結果と終了をすぐ理解できる状態を維持する。

### 起動ウインドウ方針

- 推奨初期サイズは `1180x760` とし、小さい画面では利用可能範囲へ自動縮小して画面中央に表示する。
- 推奨最小サイズは `900x620` とするが、画面がそれより小さい場合は実際に表示可能なサイズを最小値とする。
- 狭幅時は上部操作欄とフッターだけを2段化し、カードやフォントを無理に縮小しない。
- wide / narrowの境界を跨いだ時だけ既存Widgetを再配置し、レイアウト切替でWidget・カード・サムネイルを再生成しない。

### 保存安全性方針

- GUIとしまりすくんCLIのどちらも完成先へ直接書き込まず、完成先と同じフォルダに作成したDakePDF結合専用の一時ファイルへ保存する。
- 一時ファイルの書き込み・flush・closeが正常に完了した後だけ完成名へ確定し、失敗時は不完全な完成名PDFを残さず、一時ファイルを可能な限り削除する。
- 完成名へ確定する直前にも衝突を確認し、入力PDFと既存出力を上書きしない。
- `processing` はページ単位に近い粒度でキャンセル可能、`saving` はキャンセル不可とし、保存確定前に完了扱いにしない。

## 今後の改善予定

- `../../00_core/DAKE_COMMON_SPEC.md` に従いonefile単独配布を維持する。起動差を理由にonedirへ変更せず、単独動作の制約内で最適化する。既存の計測・Release履歴は保持し、次回改修・再出荷で適合を検証する。

## Codex作業時の注意

- 触ってよい: ORIGINAL.md、および明示された派生ビュー。
- 触らない: アプリ本体、README、release_body、booth_product、booth_ready、assets、distは今回の横展開では変更しない。
- 外部公開しない: 未確定のStore URLや未確認の販売導線を確定情報として書かない。
- 自動操作しない: BOOTH公開、GitHub Release更新、Store公開はこのファイル作成では行わない。

## 派生物一覧

- README.md: GitHub公開用ビュー（存在: あり）
- DAKE_META: README内の機械利用ビュー（存在: あり）
- release_body.md: GitHub Release用ビュー（存在: あり）
- booth_product.txt: BOOTH登録用ビュー（存在: あり）
- booth_ready/booth_product.txt: BOOTH登録時の実使用ビュー（存在: あり）
- Store: 自社販売ビュー。Store専用正本は作らず、このORIGINAL由来の情報を使う。

## 参照した既存ファイル

- README.md: あり
- README内DAKE_META: あり
- release_body.md: あり
- booth_product.txt: あり
- booth_ready/booth_product.txt: あり
- booth_ready/README.txt: あり
- booth_ready/注意事項.txt: あり
- assets/screenshot.webp: あり
- assets/booth_thumbnail.jpg: あり

<!-- social-video-studio-canonical-v1 -->

## 動画制作・素材管理の正本

動画制作・収録素材・本人採用状態・制作履歴の正本は **Social Video Studio** です。製品仕様はこのrepoの既存正本、投稿・予約・公開結果はPublisherを参照します。

Studio検索用の製品識別子：`dake_pdf_merge`。

ローカルで同じ作業フォルダ配下にStudioを置き、`../../../social-video-studio/VIDEO_REGISTRY.md`、`../../../social-video-studio/registry/catalog.html`、`../../../social-video-studio/registry/videos.json` を参照してください。中央StudioのGitHub remoteは未設定のため、GitHub上の中央リンクは未設定です。製品repoへ動画や制作履歴を複製しません。
