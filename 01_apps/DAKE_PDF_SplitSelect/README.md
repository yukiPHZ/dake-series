# PDFページ選択保存

PDFから必要ページだけを見て選び、すばやく抜き出すためのデスクトップアプリです。

## 特徴

- PDF 1ファイル専用の単機能設計
- サムネイル選択を主導線にした直感操作
- `1-3,5,8-10` 形式の範囲入力にも対応
- 読み込み、サムネイル生成、保存は UI を止めずに非同期処理
- 表示中の範囲だけを描画し、サムネイルはキャッシュ
- 小・標準・大・特大の4段階表示（選択状態と閲覧位置を保持）
- 右クリック／Ctrl＋クリックで閲覧専用の高解像度プレビュー

## ファイル構成

- `main.py`
- `pdf_backend.py`（PDFハンドルを所有するレンダーワーカー）
- `requirements.txt`
- `build.bat`
- `THIRD_PARTY_NOTICES.txt` / `third_party_licenses/`（PDFium配布時のライセンス文書）
- `README.md`

## 起動

```powershell
python -m pip install -r requirements.txt
python main.py
```

## しまりすくん連携CLI

`--from-shimarisu` を付けた場合のみGUIを開かず、指定ページを1つのPDFとして抽出します。

```powershell
DakePDF_Split_Select.exe --from-shimarisu --inputs "sample.pdf" --pages "1,3-5"
DakePDF_Split_Select.exe --from-shimarisu --inputs "sample.pdf" --pages "1" --output "out.pdf" --silent
DakePDF_Split_Select.exe --from-shimarisu --inputs "sample.pdf" --pages "1-3" --output "C:\Output"
```

- `--inputs` は先頭のPDFだけを使用します。
- `--pages` は `1`、`1,3,5`、`1-3`、`1,3-5` 形式に対応します。
- `--output` がPDFパスならそのPDF名、フォルダならその中へ保存します。
- `--output` 未指定時は元PDFと同じフォルダに `sample_extract_YYYYMMDD_HHMMSS.pdf` 形式で保存します。
- 不正な指定や存在しないページは短いエラーを `stderr` に出して exit code 1 で終了します。

## 使い方

1. `PDF追加` またはドラッグ＆ドロップで PDF を読み込みます。
2. サムネイルをクリックして必要ページを選びます。
3. 必要なときだけ範囲入力を使います。
4. `抽出する` で 1 つの PDF にまとめて保存します。
5. `1ページずつ出力` でページごとに保存します。

`Ctrl+O` でPDF追加、`F5` でリフレッシュできます。
リフレッシュは現在のPDF・選択・範囲入力・エラーと旧レンダー要求を破棄します。
手動指定した保存先と出力済みファイルは保持します。
サムネイルは可視範囲と近接ページだけ生成し、画像キャッシュは最大96ページです。
全サイズ合計96画像・推定64MiB以内で再利用し、画面外の全ページを生成しません。
プレビューは初期fitを100%としてホイールで50〜300%まで拡縮、左ドラッグで移動、Esc／×で閉じます。
プレビュー内では選択・解除しません。選択は一覧または範囲入力で行います。
F5やPDF切替はプレビューも閉じ、旧描画要求を破棄します。
Phase 2候補の検証・未確認項目は `docs/VISUAL_INSPECTION_REPORT.md` を参照してください（正式v1.0.2の公開成果物は変更していません）。

## 動作ルール

- サムネイル選択がある場合はそちらを優先します。
- 範囲入力が不正な場合は実行できません。
- 保存先を手動で選ばない場合は、読み込んだ PDF と同じフォルダを使います。
- 出力先に同名ファイルがある場合は、自動で連番を付けて保存します。

## ビルド

```powershell
build.bat
```

検証済みPython 3.12環境を使い、依存は `requirements.txt` の固定バージョンでビルドします。
必要なら `PYTHON_EXE` 環境変数にPython実行ファイルのフルパスを設定してください。
生成物は `dist\DakePDF_Split_Select.exe` です（onefile / noconsole）。
EXE単体を別フォルダやDesktopへコピー・移動しても起動できます。隣接する `_internal` やDLLは不要です。
実行時にはPyInstallerが必要なランタイムを一時フォルダへ展開します。
正式配布ZIPには `THIRD_PARTY_NOTICES.txt` と `third_party_licenses/` 全件を同梱します。
ライセンス文書はEXEにも埋め込みますが、隣接フォルダの有無は実行条件にしません。再配布時はZIPの文書も含めてください。
onefileの起動実測と単体コピー回帰は `docs/PDFIUM_ONEFILE_DISTRIBUTION_REPORT.md` を参照してください。
v1.0.2ではPDFium描画を維持し、EXE単体で利用できるonefile方式へ変更しました。既存のPPM表示、ページ選択、保存、CLI操作は維持しています。

## 回帰検証

```powershell
python tests/test_lifecycle.py
```

Windows上で実際のTkウィンドウを使い、一時生成PDFで検証します。
測定条件と未確認事項は `docs/PERFORMANCE_REFRESH_REPORT.md` を参照してください。

## 文言管理

- UI 文言は `main.py` の `APP_NAME` `WINDOW_TITLE` `COPYRIGHT` `UI_TEXT` で管理しています。
- フッターリンク URL は `main.py` の `FOOTER_URLS` で管理しています。
- exe 名は `DakePDF_Split_Select`、表示名は `PDFページ選択保存` として分離しています。

## DAKE_META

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
  "demo_video_path": "release_artifacts/demo.mp4",
  "demo_video_url": "",
  "social_release_path": "release_artifacts/social_release.json"
}
```

## RELEASE_BODY

- v1.0.2: onefile化によりEXE単体のコピー・移動・起動に対応。PDFium描画と選択・保存・CLIの操作は維持しています。
- ZIPを解凍し、DakePDF_Split_Select.exeを起動してください。EXE単体のコピー・移動に対応します。第三者ライセンス文書もZIPに同梱しています。
- PDFページ選択保存アプリ
- サムネイル選択に対応
- 範囲入力にも対応
- Windows向けexe
