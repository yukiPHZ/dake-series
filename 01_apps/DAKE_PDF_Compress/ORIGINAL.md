# ORIGINAL.md

## 正本宣言

このファイルは `DAKE_PDF_Compress` の真の正本です。

README.md、DAKE_META、release_body.md、booth_product.txt、Store表示などは、このファイルから派生するビューです。

## 基本情報

- app_id: dake_pdf_compress
- title: DakePDF圧縮
- short_title: PDF圧縮
- category: PDF / 圧縮
- status: available
- version: 1.2.0
- app_type: market
- completion_goal: formal_release
- price: 500円
- distribution: GitHub Release / BOOTH / dakeapp.com / Store。SHIMARISU連携CLI対象。
- target_platform: Windows
- folder_name: DAKE_PDF_Compress
- exe_name: DakePDF_Compress.exe
- booth_url: https://peakheadz.booth.pm/items/8448178
- store_url: https://store.dakeapp.com/product/?id=dake_pdf_compress
- stripe_payment_link: https://buy.stripe.com/aFa6oHeIh3ZZ6Kse250gw02
- payment_status: stripe_ready

## 目的

PDFを追加して、元PDFを上書きせずにファイルサイズを軽くした別名PDFとして保存する。

## 対象ユーザー

- メール添付や共有前にPDFを軽くしたい人
- 元PDFを壊さず、別名保存で圧縮結果を確認したい人
- SHIMARISUからPDF軽量化を呼び出したい人

## 解決する困りごと

- PDFの容量が大きく、送付や共有に時間がかかる
- 圧縮時に元PDFを上書きしてしまう不安がある
- 圧縮効果がない場合に、どのファイルを使えばよいか迷う

## 主な機能

- PDF圧縮アプリ
- PDFの性質に応じた自動圧縮（Adaptive Compression）
- 別名保存・自動連番対応
- SHIMARISU連携CLI対応
- Windows向けexe

## 使い方の要点

- PDFをドラッグ＆ドロップする。
- ファイル名、元サイズ、保存予定ファイル名を確認する。
- 圧縮して保存する。
- 完了後、保存先フォルダを確認する。

## 公開用説明の元情報

PDFを追加するだけで、画質を保ちながら内容に合った方法で軽くした別名PDFを保存できるWindows向けアプリです。

PDFを追加して、画質を保ちながらしっかり軽くします。

実務の流れを、少し静かにするための道具です。

## README生成用情報

- 概要: PDFを追加するだけで、画質を保ちながら内容に合った方法で軽くした別名PDFを保存できるWindows向けアプリです。
- 使い方: PDFをドラッグ＆ドロップする。
- 必要なもの: Windows環境。
- 注意: 元PDFは上書きしない。
- ビルド: `build.bat` を実行し、`dist/DakePDF_Compress.exe` を生成する。

## DAKE_META生成用情報

既存README内の `DAKE_META` ブロックを元にした機械利用ビュー情報です。
単独の `DAKE_META` ファイルは既存ファイルに存在しません。


```json
{
  "app_key": "dake_pdf_compress",
  "display_name": "DakePDF圧縮",
  "launcher_title": "PDF圧縮",
  "launcher_description": "PDFを追加して、画質を保ちながらしっかり軽くします。",
  "site_title": "DakePDF圧縮",
  "site_description": "PDFを追加するだけで、画質を保ちながら内容に合った方法で軽くした別名PDFを保存できるWindows向けアプリです。",
  "update_summary": "v1.2.0。pikepdf・PDFium・Pillowによる適応圧縮へ更新し、SHIMARISU CLIを維持。",
  "folder_name": "DAKE_PDF_Compress",
  "exe_name": "DakePDF_Compress.exe",
  "version": "1.2.0",
  "release_url": "https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_Compress_v1.1.0",
  "app_type": "market",
  "completion_goal": "formal_release",
  "screenshot_path": "assets/screenshot.webp",
  "status": "available",
  "show_in_launcher": true,
  "show_on_site": true
}
```

## release_body生成用情報

- PDFの内容に応じて圧縮方法を自動選択
- 圧縮後の品質確認を強化
- 写真・スキャン・図面系PDFへの対応を改善
- PDF追加時・圧縮中の操作応答性を改善
- 圧縮結果を分かりやすく表示
- SHIMARISU連携CLI互換を維持

## booth_product生成用情報

- 商品名: DakePDF圧縮
- 価格案: 500円
- 商品紹介文: PDFを追加して、画質を保ちながらしっかり軽くします。
- 補足紹介文:
  - PDFに合わせて圧縮方法を自動選択
  - 細かい設定なしで使える
  - 元PDFを上書きせず別名保存
  - 圧縮後サイズと削減率を表示
  - Windows向けexe
  - 実務の流れを、少し静かにするための道具です。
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
- 作品ファイル: booth_ready/DakePDF_Compress.zip
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_Compress_v1.1.0
- BOOTH URL: https://peakheadz.booth.pm/items/8448178

## Store表示用情報

- 商品名: DakePDF圧縮
- キャッチ: PDFを追加して、画質を保ちながらしっかり軽くします。
- キャッチ補足: 実務の流れを、少し静かにするための道具です。
- 説明: PDFを追加するだけで、画質を保ちながら内容に合った方法で軽くした別名PDFを保存できるWindows向けアプリです。
- 価格: 500円
- 画像: assets/booth_thumbnail.jpg / assets/screenshot.webp
- ダウンロード導線: Stripe決済後にprivate R2から自動ダウンロード
- Store URL: https://store.dakeapp.com/product/?id=dake_pdf_compress
- サポート方針: DAKE Storeサポート方針（contact@peakheadz.com）に準拠
- Stripe Payment Link: https://buy.stripe.com/aFa6oHeIh3ZZ6Kse250gw02
- Store販売状態: stripe_ready

Storeは本ファイルから生成される `store_products.generated.json` を販売ビューとして使用し、Store側では商品情報を手編集しない。

## 価格・販売方針

- BOOTH価格案: 500円
- BOOTH URL: https://peakheadz.booth.pm/items/8448178
- GitHub Release: https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_Compress_v1.1.0
- Store URL: https://store.dakeapp.com/product/?id=dake_pdf_compress
- Store販売: stripe_ready

## 配布・ダウンロード方針

- GitHub Releaseで `DakePDF_Compress.exe` を配布する。
- BOOTHでは `booth_ready/DakePDF_Compress.zip` を作品ファイルとして使う。
- dakeapp.com掲載対象です。
- Storeでは既存Stripe Payment LinkとBOOTH導線を表示する。

## 免責・注意事項

- Windows向けアプリです。
- ご利用は自己責任でお願いいたします。
- 大切なファイルは事前にバックアップを推奨します。
- 本ソフトウェアの無断転載・再配布を禁止します。

## 同梱ファイル方針

- exe: DakePDF_Compress.exe
- README.txt: booth_ready/README.txt (既存)
- 注意事項.txt: booth_ready/注意事項.txt (既存)
- 配布zip: booth_ready/DakePDF_Compress.zip
- 入れないもの: ソースコード、build/、dist/、*.spec、__pycache__/、個人設定ファイル

## スクリーンショット・画像方針

- assets/screenshot.webp: assets/screenshot.webp
- assets/screenshot.jpg: assets/screenshot.jpg
- assets/booth_thumbnail.jpg: assets/booth_thumbnail.jpg
- Store用画像: assets/booth_thumbnail.jpg / assets/screenshot.webp

## 今後の改善予定

既存README、release_body.md、booth_product.txtには今後の改善予定の記載なし。

現時点では未設定です。

## Codex作業時の注意

- v1.1.0正式出荷では、Adaptive Compression、GUI操作品質、依存固定、回帰済み実装を正式機能として扱う。
- SHIMARISU側コードと共通coreは変更しない。他アプリの差分を巻き込まない。
- Stripe Payment Linkは既存URLを維持し、秘密情報をrepoへ保存しない。

## 派生物一覧

- README.md: GitHub公開用ビュー。既存。
- DAKE_META: README.md内のJSONブロックとして存在。単独ファイルはなし。
- release_body.md: GitHub Release用ビュー。既存。
- booth_product.txt: BOOTH登録用ビュー。アプリ直下は 既存、`booth_ready/` は 既存。
- booth_ready/README.txt: 配布zip同梱用ビュー。既存。
- booth_ready/注意事項.txt: 配布zip同梱用ビュー。既存。
- THIRD_PARTY_NOTICES.txt と third_party_licenses/ は配布ZIPとonefile EXEに収録する。
- Store: `ORIGINAL.md` 由来の `store_products.generated.json` を使用する既存販売ビュー。

## 適応圧縮・操作仕様（v1.2.0）

- 操作は「PDFを追加 → 圧縮して保存」のみ。DPI・品質・モード選択UIを設けない。
- ページ数、画像数と頁内被覆率、テキスト量、画像色種、元容量と容量/頁を解析する。サンプル解析は最大12頁。全頁高解像度レンダリングをしない。
- pikepdf/qpdfでオブジェクト・ストリームと重複画像をロスレス最適化する。画像を含む文書ではB写真（長辺をページの150dpi相当まで、JPEG82）やC文書・スキャン（300dpi相当、JPEG92）を比較する。JPEGは色差サブサンプリングなしで書き換える。
- 検証環境は Windows x64 / CPython 3.12.4。PDF処理依存は pikepdf 10.18.3、pypdfium2 5.15.2、Pillow 13.0.0 に固定する。
- 二値FAXは解像度と白黒の画素を維持したCCITT Group 4候補を比較する。
- 非可逆の対象は標準RGBとグレーの8ビット画像。マスクや特殊な色解釈を持つ画像はロスレス処理に留める。
- 全候補でページ寸法・回転・全頁の抽出テキスト、リンク、注釈、フォーム、しおり、添付を照合する。ロスレス候補は代表ページ、画像書き換え候補は全ページで画素差と局所インク消失を検査する。
- 品質を通過し元より小さい候補を、容量・画質・時間の得点で選ぶ。僅差はロスレス優先。Aだけで90%以上削減かつ64KiB/頁未満なら追加の非可逆処理を省く。
- 圧縮は内蔵ライブラリで行う。技術的な詳細は開発ログに記録する。
- 元PDFを変更しない。完成済み一時ファイルをatomicかつ既存名を上書きしない形で公開する。*_compressed.pdf、*_compressed_2.pdfの連番を維持する。
- 5%未満は「このPDFは、すでにかなり軽いようです。」と短く伝える。効果なしは保存せず、CLIは既存のexit1を維持する。
- PDF追加直後は「PDFを確認中...」。別プロセスで検証し「圧縮できます」へ移る。常駐worker1個、待機要求は最新1件、世代IDで古い結果を破棄する。圧縮要求は破棄しない。
- 圧縮中は解析・画像最適化・PDF整理・仕上がり確認・保存の実フェーズを優先。処理中だけ不定進捗バーを動かし、停止中は空にする。8秒以後だけ共通英語フレーズを補助欄へ表示する。
- 完了は「元サイズ → 保存後サイズ」「xx.x%軽くなりました」を主情報にする。OK後に保存先フォルダを開く。ライブラリ例外は画面へ出さない。
- SHIMARISU契約維持: --from-shimarisu --inputs、成功exit0/stdout=出力パス（UTF-8、複数時1行1件）、失敗exit1/stderr=短いエラー、Tracebackなし。
- 初期860x740/min760x720、BIZ UDPGothic優先、共通フッター・アイコンとPyInstaller onefileを維持する。
- 配布EXEの比較は tests/benchmark.py の架空の写真・スキャン・二値FAX・細線・回転付きの複合PDF・圧縮済PDFを用い、元PDFのSHA-256を照合する。
- 大幅削減は未圧縮/重複画像を含むfixtureでの結果。外部送信や自動比較はしない。
- 旧エンジンの検証履歴は [開発用検証記録](dev/ADAPTIVE_BENCHMARK.md) を参照。
- PDFiumで描画オブジェクトのストローク有無と幅を確認し、0.6pt未満の線を細線として扱う。塗りつぶしのみのオブジェクトは細線扱いしない。

## バージョンの整理

v1.2.0 は適応圧縮エンジンの刷新。GUIとSHIMARISU向けCLIの契約を維持する。

既存v1.0.0 Releaseは維持する。過去の「v2」は圧縮ロジック更新の説明で、正式SemVerの2.0.0ではない。Adaptive Compression版はHuman Gateを通過し、互換CLIを維持した正式版v1.1.0として出荷する。tagは `DAKE_PDF_Compress_v1.1.0`。

## Human Gate ACCEPT（2026-09-30）

- 実Explorerからの追加、写真中心10頁PDF、大容量640頁PDF、図面・細線、GUI、CLIを確認してPASS。
- 出力PDFの再オープン、頁数一致、文字・寸法・代表頁の視覚検証を確認。
- fill-only drawingの`width=None`を正常ケースとして扱う修正と回帰試験を確認。
- Adaptive Compression基盤 `c9e0a37f29436fbfbfc1d06e8fbbf685e07b25d8`、再現バグ修正 `ddf5d14eddbc1faedeefbb8e41e7ad6518b43786` を正式版へ含める。
