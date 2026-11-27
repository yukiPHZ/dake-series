# DakePDF俯瞰名前変更

PDFを開いて、閉じて、名前を変える。その往復をなくします。

フォルダ内のPDFを1ページ目のサムネイルで俯瞰しながら、PDFごとに新しい名前を入力し、変更分だけまとめて反映するWindows向けアプリです。

## できること

- 選択フォルダ直下のPDFをサムネイルカードで一覧表示
- 各カードにPDFのページ数と実ファイル容量を表示
- 検出件数、サムネイル処理済み数・失敗数、変更待ち件数を区別して表示
- PDFごとに異なる新しいファイル名を入力
- 変更分だけを衝突させずに一括反映
- 直前に成功した一括変更を1回だけUndo
- 小・標準・大・特大の表示切替と、一覧上のマウスホイールスクロール
- 同じフォルダを選び直さず、外部で追加・削除・改名されたPDFを反映する再読み込み
- 大プレビューのホイール拡大縮小、倍率表示、ドラッグ移動
- 名前変更とUndo完了を邪魔せず伝える非モーダル表示

PDF本文の編集、OCR、AI自動命名、サブフォルダの再帰処理は行いません。

## 使い方

1. `フォルダを選ぶ` を押します。
2. 1ページ目のサムネイルを見ながら、各カードの名前欄を編集します。
3. `名前変更を反映 n` を押し、内容を確認します。
4. 必要な場合は `変更を元に戻す` で直前の一括変更を戻します。

`リフレッシュ` は現在のフォルダ選択、カード、Undo履歴、大プレビューを破棄し、起動直後の未選択状態へ戻します。未反映の入力がある場合は先に確認します。

`再読み込み` は現在選択中の同じフォルダを再スキャンします。未反映の入力がある場合は先に確認し、承認した場合だけカード、入力、Undo履歴、大プレビューを破棄して一覧を作り直します。表示サイズと選択フォルダは維持します。

サムネイルを押すと大プレビューが開きます。初期表示はウインドウに収まる100%で、ホイールにより50〜300%で拡大縮小し、拡大後は左ドラッグで移動できます。

カードの補助情報は `24ページ ｜ 3.8 MB` のように表示します。読み込み中は `ページ数確認中…`、取得できないPDFは `ページ数不明` と表示しますが、取得済みのファイル容量とカード自体は残ります。

## 安全仕様

- 反映前に全対象を検証し、1件でも問題があればファイル操作を始めません。
- 同名ファイルを上書きしません。
- 入れ替えや循環変更では一時名を挟む2段階リネームを使います。
- 処理途中の失敗時は可能な範囲で全件を元名へ戻します。
- PDF本文は変更しません。
- ネットワーク通信は行いません。

大切なファイルは事前にバックアップし、反映前の確認画面で変更内容を確認してください。

## 動作環境

- Windows
- 配布版は `DakePDF_OverviewRename.exe` 単体で起動
- 開発時は Python 3、Tkinter、Pillow、pypdfium2 が必要

## 開発とビルド

```bat
pip install -r requirements.txt
pytest -q
build.bat
```

`build.bat` はPyInstallerのonefile / noconsoleで `dist\DakePDF_OverviewRename.exe` を作成します。アプリウインドウとexeにはDAKE共通アイコン `02_assets/dake_icon.ico` を使用します。

## 第三者ライセンス

Windows配布版で使う pypdfium2 5.13.0 / PDFium 153.0.7999.0（pdfium-binaries）のwheelに記録されたライセンス文書を、`third_party_licenses/pypdfium2-5.13.0/` に収録しています。配布zipには `THIRD_PARTY_NOTICES.txt` とこのフォルダを含めます。

## v1.0.3 RC1（未公開・Human Review待ち）

正式v1.0.2から、フォルダのドラッグ＆ドロップ読み込み、「不要」チェックによる一覧順の自動連番リネーム、名前入力欄のTab/Shift+Tab移動と開いている大プレビューの連動を追加しています。画面外も含む入力状態を保持し、変更の反映とUndoは従来の安全な一括処理を使います。候補exeは実機確認用であり、GitHub Release・BOOTH・dakeapp.com・Storeの正式配布物は引き続きv1.0.2です。

## 正式版情報

v1.0.2では可視範囲だけの表示部品・画像適用へ改修しました。入力と全PDFデータは保持し、サイズ変更だけでPDFを再読み込みしません。2026-09-30、利用者のWindows実機で合成PDF800件の順次表示・末尾到達・連続サイズ切替・入力保持・rename/Undo・再読み込みを確認し、Human Review PASSとなりました。

バージョン1.0.2、販売価格500円です。配布zipは[GitHub Release](https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_OverviewRename_v1.0.2)と[BOOTHの既存商品](https://peakheadz.booth.pm/items/8798555)で提供します。

## DAKE_META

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
  "release_url": "https://github.com/yukiPHZ/dake-series/releases/tag/DAKE_PDF_OverviewRename_v1.0.2",
  "app_type": "market",
  "completion_goal": "formal_release",
  "screenshot_path": "assets/screenshot.webp",
  "status": "available",
  "show_in_launcher": true,
  "show_on_site": true
}
```

## RELEASE_BODY

- PDFの1ページ目サムネイルをフォルダ単位で俯瞰表示
- PDFごとに入力した名前を変更分だけ安全に一括反映
- 衝突事前検証、ロールバック、直前の一括変更のUndoに対応
- 固定worker・PDFium排他制御と可視範囲の部品・画像更新で一覧操作の応答性を維持
- 再読み込み、特大表示、プレビューzoom・pan、ページ数・容量・失敗数表示に対応

合成PDF800件でWindows実機Human Review PASS。初回表示、末尾到達、連続サイズ切替、名前入力保持、rename/Undo、再読み込みを確認。
