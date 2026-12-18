# Dakeメール添付抽出

バージョン 1.0.0 / Windows

## 使い方
Outlookクラシックからメールをドロップするか、MSG・EMLをまとめて選択します。ダウンロード内の日時付きフォルダが開きます。送信者名は既定で付加されます。

メール情報を保存すると本文と個人情報も含まれます。共有前に内容を確認してください。PDF画像化は通常300dpi、細かな注記には600dpiを選べます。容量が増え、元の資料にない細部は復元できません。署名画像の判別はメールの指定に依存します。リンク添付や埋め込みオブジェクトは対象外です。信頼できない添付は開かないでください。

## ビルド
Python 3.12で python -m pip install -r requirements.txt の後に build.bat を実行。OLEドロップはpywin32、MSGはolefile、画像化はPDFiumとPillowを使用。利用時はexe単体で動作します。

## DAKE_META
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

## RELEASE_BODY
- Outlookクラシックのドロップ、MSG・EMLに対応
- 送信者名の付加、メール情報の保存、PDFのPNG出力
- Windows向け単独exe

## 開発時のテスト
合成PDFの作成に限り、追加で reportlab を使用します。python -m unittest -v で実行します。
