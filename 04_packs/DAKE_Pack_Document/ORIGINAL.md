# ORIGINAL.md

## 正本宣言

このファイルは `DAKE_Pack_Document` のPack商品の真の正本です。

README.md、PACK_META、pack_manifest.json、booth_product.txt、pack_ready、Store表示などは、このファイルから派生するビュー、またはこのファイルを補助する参照情報です。

単品アプリ側の `ORIGINAL.md` は、各アプリ自体の真の正本です。

Pack側の `ORIGINAL.md` は、複数アプリ・素材・説明・価格・zip構成を束ねる商品としての真の正本です。

## 基本情報

- pack_id: `DAKE_Pack_Document`
- title: DAKE 書類整理パック
- short_title: DAKE 書類整理パック
- category: 書類整理Pack
- status: available
- version: 2.0.1
- price: 2980円
- distribution: Store（Stripe Payment Link + R2自動配信） / BOOTH並行販売
- target_platform: Windows
- pack_type: document_pack

## Packの目的

PDFや画像・フォルダの日常的な書類整理作業を、ひとつのパックからまとめて導入・活用できるようにするためのPack。

## 対象ユーザー

日常業務でPDF・画像・フォルダの書類整理をまとめて効率化したい方。

## Packとして解決する困りごと

PDFの結合・選択分割・圧縮・ページ並べ替え・差し込み・俯瞰リネーム、フォルダ中身リネーム、画像PDF化・画像リサイズ・A4貼り付けを個別に探す手間を減らし、書類整理の流れを止めにくくする。

## Packとしての価値

- 書類整理でよく使う10本（有料9本＋無料版「DakePDF結合」）をまとめて収録（有料9本合計6,440円相当 → 2,980円・3,460円お得／無料版「DakePDF結合」も同梱の計10本）。
- PDFと画像・フォルダまわりの軽作業をすべて最新onefile exeで一括導入できる。
- 各アプリの詳細は単品アプリ側ORIGINALに任せ、Pack側では構成と販売導線を正本化する。

## 同梱アプリ・構成物

| item | type | folder | role | original |
|---|---|---|---|---|
| DakePDF結合 | app | `DAKE_PDF_Merge` | 複数PDFをひとつにまとめる。 | `01_apps/DAKE_PDF_Merge/ORIGINAL.md` |
| DakeImageToPDF | app | `DAKE_Image_ToPDF` | 画像ファイルをPDF化する。 | `01_apps/DAKE_Image_ToPDF/ORIGINAL.md` |
| Dake画像リサイズ | app | `DAKE_Image_Resize` | 画像サイズをまとめて調整する。 | `01_apps/DAKE_Image_Resize/ORIGINAL.md` |
| 貼る | app | `DAKE_Image_PasteA4` | 画像をA4用紙に配置して印刷しやすくする。 | `01_apps/DAKE_Image_PasteA4/ORIGINAL.md` |
| DakePDF分割Select | app | `DAKE_PDF_SplitSelect` | サムネイルを見ながら必要なページだけ選んで分割する。 | `01_apps/DAKE_PDF_SplitSelect/ORIGINAL.md` |
| DakePDF圧縮 | app | `DAKE_PDF_Compress` | 画質を保ちながらPDFを軽くする。 | `01_apps/DAKE_PDF_Compress/ORIGINAL.md` |
| DakePDFページ並べ替え | app | `DAKE_PDF_Reorder` | PDFのページ順を並べ替えて保存する。 | `01_apps/DAKE_PDF_Reorder/ORIGINAL.md` |
| DakePDF差し込み | app | `DAKE_PDF_Insert` | 元PDFの好きなページ間に別PDFを差し込む。 | `01_apps/DAKE_PDF_Insert/ORIGINAL.md` |
| DakePDF俯瞰名前変更 | app | `DAKE_PDF_OverviewRename` | PDFの中身を俯瞰しながらファイル名を一括変更する。 | `01_apps/DAKE_PDF_OverviewRename/ORIGINAL.md` |
| Dake名前フォルダ中身見ながら変更 | app | `DAKE_Folder_OverviewRename` | フォルダの中身を見ながらフォルダ名をまとめて整理する。 | `01_apps/DAKE_Folder_OverviewRename/ORIGINAL.md` |

## 単品販売との差分

- 単品販売との価格差: 収録10本のうち有料9本の単品合計6,440円（500円×6本＋980円×2本＋1,480円×1本）に対し、Pack価格は2,980円（3,460円お得／無料版「DakePDF結合」も同梱の計10本）。
- Pack限定の同梱物: 収録アプリZIP10本をまとめたPack ZIP、Pack用README、Pack用注意事項、集約版 `THIRD_PARTY_NOTICES.txt` / `third_party_licenses/`、Pack商品画像
- Pack限定の説明: Packとしての概要、収録アプリ一覧、Pack ZIPの使い方
- Pack限定ではないもの: 各アプリの機能、各アプリのRelease URL、各アプリのBOOTH URL

## Packに含めるもの / 含めないもの

### 含めるもの

- 収録アプリ10本の配布zip
- Pack用README（`README.txt`）
- Pack用注意事項（`注意事項.txt`）
- 集約版 `THIRD_PARTY_NOTICES.txt` および `third_party_licenses/`
- Pack商品画像

### 含めないもの

- ソースコード
- build/
- dist/
- *.spec
- 個人設定ファイル
- APIキーや個人情報

## zip構成

- zip名: `DAKE_Pack_Document.zip`
- Pack zip path: `04_packs/DAKE_Pack_Document/pack_ready/DAKE_Pack_Document.zip`
- Pack zip size: 193712199 bytes
- Pack zip sha256: `7ebc82eb1a105b6d95ff1d25f211ddd124221d83796379376db7838a3beb48c9`
- 同梱exe: 収録アプリZIP内の最新onefile exeを使用
- 同梱README: `README.txt`
- 注意事項: `注意事項.txt`
- ライセンス表記: `THIRD_PARTY_NOTICES.txt` / `third_party_licenses/`
- 入れないもの: ソースコード、build、dist、spec、個人設定ファイル、APIキー、個人情報

### 収録アプリZIP

- `apps/DAKE_PDF_Merge/DakePDF_Merge.zip`
- `apps/DAKE_Image_ToPDF/DakeImageToPDF.zip`
- `apps/DAKE_Image_Resize/Dake_Image_Resize.zip`
- `apps/DAKE_Image_PasteA4/DakeImage_PasteA4.zip`
- `apps/DAKE_PDF_SplitSelect/DakePDF_Split_Select.zip`
- `apps/DAKE_PDF_Compress/DakePDF_Compress.zip`
- `apps/DAKE_PDF_Reorder/DakePDF_Reorder.zip`
- `apps/DAKE_PDF_Insert/DakePDF_Insert.zip`
- `apps/DAKE_PDF_OverviewRename/DakePDF_OverviewRename.zip`
- `apps/DAKE_Folder_OverviewRename/DakeFolder_OverviewRename.zip`

## 公開用説明の元情報

PDF結合・分割・圧縮・並べ替え・差し込み・俯瞰リネーム、フォルダ中身リネーム、画像PDF化・リサイズ・A4貼り付けの10本をまとめた書類整理パックです。

書類整理でよくある小さな作業を、ひとつずつ軽く処理できます。

### できること

- 複数PDFをひとつにまとめる（DakePDF結合 v1.1.1）
- 画像ファイルをPDFにする（DakeImageToPDF）
- 画像サイズをまとめて調整する（Dake画像リサイズ）
- 画像をA4用紙に配置して印刷しやすくする（貼る）
- 必要なページだけ選んでPDF分割する（DakePDF分割Select）
- 画質を保ちながらPDFを軽くする（DakePDF圧縮 v1.2.0）
- PDFのページ順を並べ替える（DakePDFページ並べ替え）
- 元PDFの好きなページ間に別PDFを差し込む（DakePDF差し込み）
- PDFの中身を一覧しながらファイル名を変更する（DakePDF俯瞰名前変更）
- フォルダの中身を見ながらフォルダ名をまとめて変更する（Dake名前フォルダ中身見ながら変更）

### 使い方

1. パックZIPを解凍します。
2. `apps/` フォルダ内の使いたいアプリのZIPを解凍します。
3. 各アプリの `.exe` を起動して使います。

### 注意事項

- Windows向けです。
- 大切なファイルは事前にバックアップしてください。
- 各アプリの詳しい使い方は、収録アプリ側のREADMEを確認してください。

## README生成用情報

- 概要: PDF結合・分割・圧縮・並べ替え・差し込み・俯瞰リネーム、フォルダ中身リネーム、画像PDF化・リサイズ・A4貼り付けの10本をまとめた書類整理パックです。
- 収録内容: DakePDF結合, DakeImageToPDF, Dake画像リサイズ, 貼る, DakePDF分割Select, DakePDF圧縮, DakePDFページ並べ替え, DakePDF差し込み, DakePDF俯瞰名前変更, Dake名前フォルダ中身見ながら変更
- 使い方: Pack ZIPを解凍し、appsフォルダ内の各アプリZIPを解凍して、使いたいアプリのexeを起動する。
- 必要なもの: Windows環境
- 注意: 各アプリの詳しい使い方は、収録アプリ側のREADMEまたはORIGINALを確認する。

## PACK_META生成用情報

```json
{
  "folder_name": "DAKE_Pack_Document",
  "display_name": "DAKE 書類整理パック",
  "product_type": "pack",
  "status": "available",
  "version": "2.0.1",
  "price": 2980,
  "booth_url": "https://peakheadz.booth.pm/items/8448353",
  "included_apps": [
    "DAKE_PDF_Merge",
    "DAKE_Image_ToPDF",
    "DAKE_Image_Resize",
    "DAKE_Image_PasteA4",
    "DAKE_PDF_SplitSelect",
    "DAKE_PDF_Compress",
    "DAKE_PDF_Reorder",
    "DAKE_PDF_Insert",
    "DAKE_PDF_OverviewRename",
    "DAKE_Folder_OverviewRename"
  ],
  "show_in_booth_assist": true,
  "show_on_dashboard": true,
  "tags": [
    "PDF",
    "画像",
    "フォルダ",
    "書類整理",
    "Windows",
    "実務",
    "ツール"
  ],
  "summary": "PDF結合・分割・圧縮・並べ替え・差し込み・俯瞰リネーム、フォルダ中身リネーム、画像PDF化・リサイズ・A4貼り付けの10本をまとめた書類整理パックです。",
  "copyright": "PEAKHEADZ"
}
```

## booth_product生成用情報

- 商品名: DAKE 書類整理パック
- 価格案: 2980円
- 商品紹介文: PDF結合・分割・圧縮・並べ替え・差し込み・俯瞰リネーム、フォルダ中身リネーム、画像PDF化・リサイズ・A4貼り付けの10本をまとめた書類整理パックです。
- タグ:
  - PDF
  - 画像
  - フォルダ
  - 書類整理
  - Windows
  - 実務
  - ツール
- 商品画像: `assets/booth_thumbnail.jpg`
- 補助画像: `pack_ready/booth_thumbnail.jpg`
- 作品ファイル: `04_packs/DAKE_Pack_Document/pack_ready/DAKE_Pack_Document.zip`
- BOOTH URL: https://peakheadz.booth.pm/items/8448353

## Store表示用情報

- 商品名: DAKE 書類整理パック
- キャッチ: PDF・画像・フォルダの書類整理10本を、まとめて静かに進めるPack。
- 説明: PDF結合・選択分割・圧縮・ページ並べ替え・PDF差し込み・PDF俯瞰リネーム・フォルダ中身リネームに加え、画像PDF化・リサイズ・A4貼り付けの全10本を収録した書類整理向けパックです（有料9本合計6,440円相当 → 2,980円・3,460円お得／無料版「DakePDF結合」も同梱の計10本）。
- 価格: 2980円
- 画像: `assets/booth_thumbnail.jpg`
- ダウンロード導線: Stripe Checkout Session検証後にprivate R2から自動ダウンロード
- サポート方針: `DAKE_STORE_OPERATION_RULE.md` に準拠
- Stripe Payment Link: https://buy.stripe.com/8x2bJ18jT5432uc9LP0gw1i
- Store販売状態: stripe_ready

## 価格・販売方針

Pack価格は 2,980円（旧1,480円・4本構成から10本構成へ改定）。

DAKE Store（Stripe Payment Link + Cloudflare R2 自動配信）および BOOTH 並行販売。

## 配布・ダウンロード方針

- BOOTH URL: https://peakheadz.booth.pm/items/8448353
- Pack ZIP: `04_packs/DAKE_Pack_Document/pack_ready/DAKE_Pack_Document.zip`
- Store配布導線: store.dakeapp.com（Stripe Payment Link + private R2自動配信）

## 免責・注意事項

```text
【注意事項】

・このZIPはDAKEシリーズのパック商品です
・収録アプリは、それぞれのZIPを解凍してから起動してください
・Windows向けアプリです
・大切なファイルは事前にバックアップしてください
・本パックおよび収録アプリの無断転載・再配布を禁止します
・環境によっては起動時にWindowsの警告が表示される場合があります

PEAKHEADZ
https://peakheadz.com
```

## 同梱ファイル方針

- apps/: 収録アプリ10本の配布ZIPを配置する。
- README.txt: Pack概要、収録アプリ10本、使い方を記載する。
- 注意事項.txt: Windows向け、バックアップ推奨、無断転載禁止、Windows警告の可能性を記載する。
- THIRD_PARTY_NOTICES.txt / third_party_licenses/: pikepdf、qpdf、pypdfium2、PDFium、Pillow 等のサードパーティライセンスを集約同梱する。
- 画像: Pack商品画像をPack素材として保持する。
- 入れないもの: ソースコード、build、dist、spec、個人設定、APIキー、個人情報。

## Stripe情報

- payment_status: stripe_ready
- stripe_payment_link: https://buy.stripe.com/8x2bJ18jT5432uc9LP0gw1i
- purchase_delivery_method: stripe_session_private_r2
- delivery_file: `DAKE_Pack_Document.zip`
- delivery_path: `04_packs/DAKE_Pack_Document/pack_ready/DAKE_Pack_Document.zip`
- delivery_file_size: 193712199 bytes
- delivery_file_sha256: `7ebc82eb1a105b6d95ff1d25f211ddd124221d83796379376db7838a3beb48c9`
- included_apps: DAKE_PDF_Merge, DAKE_Image_ToPDF, DAKE_Image_Resize, DAKE_Image_PasteA4, DAKE_PDF_SplitSelect, DAKE_PDF_Compress, DAKE_PDF_Reorder, DAKE_PDF_Insert, DAKE_PDF_OverviewRename, DAKE_Folder_OverviewRename

## 更新履歴

- 2026-11-29: v2.0.0 収録10本構成（主力PDF群＋第2弾2本追加）および価格2,980円へ改定。pypdfium2ライセンス集約同梱・最新onefile exe再梱包。
- 2026-12-04: v2.0.1 DakePDF結合を v1.1.1、DakePDF圧縮を v1.2.0 に差し替え、集約ライセンスを更新。収録10本と価格を維持。
