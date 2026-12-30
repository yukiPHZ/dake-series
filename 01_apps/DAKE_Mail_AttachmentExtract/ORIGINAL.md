# ORIGINAL.md

## 正本宣言
Dakeメール添付抽出の製品仕様の正本。READMEとリリース文は派生物。

## DAKE共通仕様への準拠
[共通仕様](../../00_core/DAKE_COMMON_SPEC.md)に準拠。

## 基本情報
- app_id: dake_mail_attachmentextract
- title: Dakeメール添付抽出
- short_title: メール添付抽出
- category: メール
- status: available
- version: 1.0.0
- price: 1980円
- distribution: DAKE Store
- target_platform: Windows

## 目的
メールを入れるだけ。添付ファイルが取り出せる。資料の前処理をローカルで終え、AIの利用枠を資料の読解と判断に使う。

## 対象ユーザー
手書きの不動産査定書など、複数の相手から業務資料を受け取る人。

## 解決する困りごと
個別保存や同名資料の取り違え、送信者との照合、細かい数字や注記の画像化の手間を減らす。

## 主な機能
- Outlookクラシックの仮想ファイルと通常のドロップを区別し、複数メールを即時処理。署名などのインライン画像は除外。
- 送信者の表示名が取れたときだけ「飯田_野田市柳沢.pdf」のように付加（既定ON）。OFFで元の名前を使用。
- 任意のメール情報.txt（既定OFF）は処理ごとに1つ。メール別に送信者名、アドレス、受信日時、件名、保存後の添付名、本文を記載。不明値は推測しない。
- PDFの画像化は既定OFF。詳細は変換処理を参照。

## 使い方の要点
メールをドロップするかファイルを選ぶ。保存先と各オプションは主画面、画質設定は画像化時のみ表示。結果欄で保存名、添付なし、失敗対象を確認。完了時にフォルダを開き、ボタンで再表示できる。必要な資料だけ手動でAIへ渡す。

## CLI連携・外部ツール
pywin32、olefile、PDFium（pypdfium2）、Pillowを同梱。外部CLI・PATH不要。破損メール、保存失敗、暗号化PDFなどは個別に通知し他の処理を続行。

## 対応形式・非対応形式
MSG、EMLからPDF、Excel、Word、画像、ZIPなどの実体付きファイルを抽出。リンクのみの添付や埋め込みOLEオブジェクトの変換は対象外。

## やらないこと / 非ゴール
OCR、査定、Excel転記、アドイン、クラウド連携、AI・外部API、ZIP化・展開は行わない。

## 設定・ログ・保存方針
保存先とオプションをLocalAppDataに保存。履歴・ログなし。仮想メールは一時保存後に破棄。初期保存先はWindowsのダウンロード。1操作につき DAKE_メール添付抽出_YYYYMMDD_HHMMSS を1つ作りメール別に分けない。

## 非破壊・上書き禁止方針
元メールを変更・削除しない。添付バイト列を維持し、Windows禁止文字・予約名を処理。同名ファイル・フォルダは連番で区別し排他的に作成する。

## メール・送信方針
送受信・下書き作成なし。本文・連絡先のテキスト出力は明示選択時のみ。

## ゲーム・遊び方 / 操作方法
該当なし。

## 計算・入力項目 / 計算結果 / 免責
該当なし。

## 動画・音声・変換処理
PDF全ページを300dpi（標準）または600dpiで直接描画し、AI解析用/保存名_p001.png から連番保存。任意の弱いコントラスト・シャープネス補正で二値化を避ける。失敗時もPDFは保持。

## 公開用説明の元情報
メールを入れるだけ。添付ファイルが取り出せる。

## README生成用情報
使い方、出力、注意、依存、build.batを記載。

## DAKE_META生成用情報
```json
{
  "app_key": "dake_mail_attachmentextract",
  "display_name": "Dakeメール添付抽出",
  "launcher_title": "メール添付抽出",
  "launcher_description": "複数メールから添付をまとめて保存",
  "site_title": "Dakeメール添付抽出",
  "site_description": "メールを入れるだけ。添付ファイルが取り出せる。",
  "update_summary": "MSG・EMLの一括抽出とPDF画像化",
  "folder_name": "DAKE_Mail_AttachmentExtract",
  "exe_name": "DakeMail_AttachmentExtract.exe",
  "release_url": "https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_Mail_AttachmentExtract_v1.0.0",
  "app_type": "desktop",
  "completion_goal": "添付をまとめて保存",
  "screenshot_path": "assets/screenshot.webp",
  "status": "available",
  "show_in_launcher": false,
  "show_on_site": true
}
```

## release_body生成用情報
- Outlookクラシックのドロップ、MSG・EMLに対応
- 送信者名の付加、メール情報の保存、PDFのPNG出力
- Windows向け単独exe

## booth_product生成用情報
未設定。

## Store表示用情報
- 商品名: Dakeメール添付抽出
- キャッチ: メールをドロップして、添付ファイルをまとめて保存。
- 説明: OutlookクラシックのメールやMSG・EMLから添付を一括保存。送信者名の付加、メール情報の保存、PDFの300・600dpi画像化にも対応。Windowsでローカル処理。
- 価格: 1980円
- 画像: https://dakeapp.com/assets/images/apps/mail-attachment-extract/screenshot-01.webp
- ダウンロード導線: Stripe決済後にprivate R2から配布。
- payment_status: stripe_ready

## 価格・販売方針
税込1,980円の買い切り（2026-12-30改定予定／発売時2026-12-19は税込500円）。販売先はDAKE Store。

## 配布・ダウンロード方針
GitHub Releaseにリリース履歴を掲載。配布ZIPは決済後にDAKE Store経由で提供。
- purchase_delivery_method: stripe_session_private_r2
- purchase_delivery_ready: yes
- delivery_object_key: desktop/dake_mail_attachmentextract/current.zip

## 免責・注意事項
拡大で失われた情報は復元できない。600dpiでは容量やAI利用枠が増える場合がある。原本と照合し、個人情報の共有範囲を確認する。

## 同梱ファイル方針
販売ZIPに単独exeと第三者ライセンスを同梱。メール・設定・試験資料を含めない。

## スクリーンショット・画像方針
配布exeの起動直後を assets/screenshot.webp に掲載。

## 今後の改善予定
実際の手書き査定書でPDF画像化の効果を確認する。

## Codex作業時の注意
公開・販売はユーザーが明示した範囲で行う。

## 派生物一覧
README.md（DAKE_METAとRELEASE_BODYを含む）、release_body.md。公式サイトとDAKE Storeは正本から派生。

## ローカル検証記録（1.0.0）
- Windows上で単独exeの起動、合成MSG・EMLの同時入力（起動引数）、保存、Explorer自動表示を確認。OLE登録、Shellの複数ファイル、仮想ファイルのHGLOBAL・IStream・IStorageを検証。Outlookクラシック実機テストは菊田本人が実施し、合格と報告。
- A4相当2ページの合成PDF 1,918バイトに細線と4ptの数字を配置。補正なしでPNG合計300dpi 72,106バイト、600dpi 248,477バイト。300dpiで数字を判読でき、600dpiで交差部を拡大確認できた。実査定書やAI認識率は未検証。
- メモリ保護のため1ページ8,500万画素超は画像化をスキップする。原本は残す。

## Commerce

- stripe_payment_link: https://buy.stripe.com/6oU28r0Rr9kj2uc5vz0gw1n
