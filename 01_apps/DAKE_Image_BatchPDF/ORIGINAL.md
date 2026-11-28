# ORIGINAL.md

## 正本宣言

このファイルは `DAKE_Image_BatchPDF` の真の正本です。

README.md、DAKE_META、release_body.md、booth_product.txt、Store表示などは、このファイルから派生するビューです。

## 基本情報

- app_id: `DAKE_Image_BatchPDF`
- internal_app_name: Dake画像まとめPDF
- title: Dake画像まとめPDF
- short_title: 画像まとめPDF
- version: 1.0.1
- price: 500円
- display_name: 画像まとめPDF
- window_title: 画像まとめPDF
- folder_name: `01_apps/DAKE_Image_BatchPDF/`
- exe_name: `DakeImage_BatchPDF.exe`
- category: 画像/PDF
- target_platform: Windows
- status: available
- app_type: market
- completion_goal: formal_release

## 公開・販売状態

- GitHub Release: 未公開
- BOOTH: 未公開
- dakeapp.com: 未公開
- Store: preparing
- 価格: 500円
- `status`: `available`
- 正式公開指示があるまで、外部公開、販売登録、価格決定は行わない

## 目的

複数の画像ファイルを追加し、順番を確認・変更してから、1つのPDFファイルとして保存するためのDAKEアプリです。

## 実務背景

iPhone等から複数画像のみが送られてきた後の、案件フォルダ整理・共有・閲覧を楽にするため、複数画像を1つのPDFへまとめる。

物件写真、現場写真、設備写真などが画像ファイルのまま大量に届くと、転送、社内共有、案件フォルダ内での確認、後日の資料確認に摩擦が出ます。

このアプリでは、画像を追加し、並べ、配置を選び、PDFとして保存するところまでを最短で終わらせます。

## 対象ユーザー

- iPhone等から届いた複数画像を案件資料としてまとめたい人
- 物件写真、現場写真、設備写真を1つの確認用PDFにしたい人
- 写真管理や画像編集ではなく、共有しやすいPDF化だけを短く終わらせたい人

## 入力

- JPG
- JPEG
- PNG
- BMP
- WEBP
- HEIC
- HEIF

## 処理

1. 複数画像をドラッグ＆ドロップまたはファイル選択で追加する。
2. 追加画像の順番番号、サムネイル、ファイル名を表示する。
3. 選択画像を上へ / 下へ移動して順番を変える。
4. 選択画像を削除、またはすべてクリアする。
5. PDF配置を `1ページに1枚` または `1ページに4枚` から選ぶ。
6. EXIF Orientationを正規化し、必要に応じて透明画像を白背景へ合成する。
7. 配置枠に対する0度と時計回り90度の最大表示面積を比較し、より大きく表示できる向きを採用する。
8. A4縦、白背景、元画像の縦横比維持、切り取りなしでPDFを作成する。

## 出力

- 1つのPDFファイル
- 1ページ1枚の初期保存名: `Dake_画像まとめ_1枚配置_YYYYMMDD_HHMMSS.pdf`
- 1ページ4枚の初期保存名: `Dake_画像まとめ_4枚配置_YYYYMMDD_HHMMSS.pdf`
- 同名ファイルが存在する場合は、拡張子の前へ `_2`、`_3` のような連番を付けて既存PDFを上書きしない
- 保存先とファイル名はユーザーが選択する
- 保存完了後に完了ダイアログを表示し、保存先フォルダを開く

## 回転仕様

各画像は次の順で処理する。

1. 画像を読み込む。
2. EXIF Orientationを正規化する。
3. 必要に応じて透明画像を白背景へ合成する。
4. 実際の配置枠に対する0度配置時の最大表示面積を計算する。
5. 同じ配置枠に対する時計回り90度配置時の最大表示面積を計算する。
6. より大きく表示できる向きを採用する。

- 90度回転を採用する場合は時計回り90度へ統一する
- 同一またはほぼ同一の表示面積では0度を優先する
- 元画像の縦横比を維持する
- 画像をトリミングしない
- 画像を引き伸ばさない
- 配置枠内で最大表示する
- 中央配置する
- PDFの背景は白とする

## 1ページ1枚仕様

- 画像1枚につきPDF 1ページ
- A4縦のページ内に、余白を確保して画像全体を最大表示
- 元画像の縦横比を維持
- 画像を切り取らない
- 画像を引き伸ばさない
- 中央配置
- A4縦の実際の配置可能領域に対して0度と時計回り90度の表示面積を比較する

## 1ページ4枚仕様

- A4縦を2列×2行に分ける
- 配置順は左上、右上、左下、右下
- 5枚目以降は次ページへ送る
- 端数枠は空白のままにする
- 端数画像を複製しない
- 端数画像を無理に拡大しない
- 各配置枠に対して0度と時計回り90度の表示面積を個別に比較する
- 最終ページも2列×2行の固定配置を維持する
- 残数が1枚、2枚、3枚の場合も可変レイアウトへ変更しない
- 画像5枚の場合、2ページ目は左上へ5枚目を配置し、残り3枠を空白とする

## iPhone / HEIC対応方針

- `pillow-heif` を利用してHEIC / HEIFをPillowで読み込む
- PyInstaller buildでは `--collect-all=pillow_heif` を指定する
- HEIC / HEIFはコード上だけでなく、exeでの読込確認対象とする
- EXIF Orientationは `ImageOps.exif_transpose()` で補正する

## 透明画像対応

- PNG / WEBP等の透明画像は白背景へ合成する
- PDF出力時に黒背景化しないようRGB化してから配置する

## 非破壊方針

- 元画像を削除しない
- 元画像を移動しない
- 元画像を上書きしない
- PDFは一時ファイルへ生成し、完成後に保存先へ確定する

## UI方針

- DAKE共通UIに合わせる
- 白 / ライトグレー基調
- フラットで静かな実務向けUI
- UI文言は `APP_NAME`、`WINDOW_TITLE`、`COPYRIGHT`、`UI_TEXT` で一元管理する
- フッターはDAKE共通文言を省略しない

## 応答性方針

- サムネイル生成とPDF生成はworker threadで実行する
- UI更新はqueueとafterで行う
- PDF生成中は進捗を表示する
- PDF生成中はキャンセル要求を受け付ける
- キャンセルは画像単位またはページ単位の境界で安全に処理する
- 画像一覧は画像ごとの既存Canvas itemを再利用し、追加では新しい行だけを生成する
- 選択変更では変更前後の行だけを更新し、上下移動では対象2行だけを再配置する
- 削除では対象行を破棄して後続行だけを詰め、軽い操作で一覧全体をdestroy / recreateしない
- ウインドウリサイズでは既存Canvas itemの座標と幅だけを更新し、サムネイルを再生成しない
- サムネイルと画像寸法は追加時に1回取得して画像項目に保持し、選択・移動・削除では画像ファイルを再読込しない
- PDF出力順は画面一覧のデータ配列順と常に一致させる

## やらないこと / 非ゴール

- 既存の `DAKE_Image_ToPDF` を置き換えない
- 画像編集アプリにしない
- 写真管理アプリにしない
- OCRを入れない
- AIを入れない
- 案件管理機能を入れない
- 余計な設定項目を増やさない

## 技術構成

- GUI: tkinter
- D&D: tkinterdnd2
- 画像処理: Pillow
- HEIC / HEIF: pillow-heif
- PDF生成: reportlab
- build: PyInstaller

## DAKE_META生成用情報

```json
{
  "app_key": "DAKE_Image_BatchPDF",
  "display_name": "画像まとめPDF",
  "launcher_title": "画像まとめPDF",
  "launcher_description": "複数画像を順番どおり1つのPDFにまとめます。",
  "site_title": "Dake画像まとめPDF",
  "site_description": "複数の画像を並べて、1ページ1枚または4枚のPDFにまとめるWindows向けDAKEアプリです。",
  "version": "1.0.1",
  "update_summary": "フッター導線を最新仕様へ更新し、ビルド構成と品質チェックを整備しました。",
  "folder_name": "DAKE_Image_BatchPDF",
  "exe_name": "DakeImage_BatchPDF.exe",
  "release_url": "",
  "booth_url": "",
  "store_url": "",
  "screenshot_path": "assets/screenshot.webp",
  "status": "available",
  "show_in_launcher": false,
  "show_on_site": false,
  "app_type": "market",
  "completion_goal": "formal_release"
}
```

## release_body生成用情報

- 複数画像を並べ替え、順番どおり1つのPDFにまとめます。
- 1ページ1枚 / 1ページ4枚を選べ、4枚配置は最終ページも2列×2行固定です。
- JPG / JPEG / PNG / BMP / WEBP / HEIC / HEIFに対応し、EXIF Orientationと透明画像を補正します。
- 配置枠ごとに0度と時計回り90度を比較し、縦横比を保ったままトリミングせず大きく配置します。
- 配置モードと日時を含む保存名を使い、同名ファイルは連番で上書きを防ぐWindows向けexeです。

## Codex作業時の注意

- 既存の単体画像→PDFアプリを変更しない
- 新規独立アプリとして扱う
- build/、dist/、*.spec、*_config.json、__pycache__/、*.pyc、exeを通常commitへ含めない
- GitHub Release公開、BOOTH登録、dakeapp.com公開、Store登録、Stripe変更、SNS投稿は別指示まで行わない
## booth_product生成用情報

- 商品名: Dake画像まとめPDF
- 価格案: 500円
- 商品紹介文: 複数の画像を並べて、1ページ1枚または4枚のPDFにまとめるWindows向けDAKEアプリです。HEIC/HEIFや透明画像にも対応します。
- タグ:
  - PDF
  - 画像
  - Windows
  - 実務
  - ツール
  - 仕事効率化
  - 軽量
  - シンプル
- 商品画像: assets/booth_thumbnail.jpg
- 補助画像: assets/screenshot.jpg
- 作品ファイル: booth_ready/DakeImage_BatchPDF.zip

## Store表示用情報

- 商品名: Dake画像まとめPDF
- キャッチ: 複数画像を順番どおり1つのPDFにまとめるWindows向けアプリ（1枚/4枚配置・HEIC対応）。
- 説明: 複数の画像をドラッグ＆ドロップで追加し、順番を確認・並べ替えてから1つのA4縦PDFにまとめます。1ページ1枚・1ページ4枚（2×2固定）に対応し、iPhoneのHEIC/HEIF画像やEXIF回転・透過PNGも自動補正します。
- 価格: 500円
- 画像: assets/booth_thumbnail.jpg
- ダウンロード導線: Stripe Checkout Session検証後にprivate R2から自動ダウンロード（Stripe Payment Link設定待ち）
- Stripe Payment Link: https://buy.stripe.com/8x2dR96bLfIHd8Q8HL0gw0X
- Store販売状態: stripe_ready
## 免責・注意事項

- Windows向けアプリです。
- ご利用は自己責任でお願いいたします。
- 大切なファイルは事前にバックアップを推奨します。
- 本ソフトウェアの無断転載・再配布を禁止します。
- 環境によっては起動時にWindowsの警告が表示される場合があります。
