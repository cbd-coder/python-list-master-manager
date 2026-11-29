# MasterList Manager v0.7

Excelで分散管理していた情報をSQLiteで一元管理し、用途別リストを生成するWindows向けデスクトップアプリ。外部サーバー不要。単一ユーザー向け。

## 起動（開発者）

PythonをインストールしたWindowsで、フォルダを開き以下を実行する。

```powershell
py -m pip install -r requirements.txt
py masterlist.py
```

## EXEの作成（開発者）

`Build_EXE.bat` をダブルクリックする。専用仮想環境に依存ライブラリを導入し、PyInstallerで `dist\MasterList.exe` を生成する。Windowsで実行して検証すること。配布先にPythonは不要だが、組織のIT部門の許可が必要な場合がある。未署名EXEの警告や実行制限を回避しないこと。

## 操作マニュアル

### 初期設定
1. Master Data → Import Excel：1行目が列名のExcelを選択。初回取り込み用。サンプルまたは許可済みデータを使用。
2. Field Settings → Edit Field：Text、Number、Date、Choiceなどを選択。Choiceの候補はカンマ区切り。Requiredは必須、Uniqueは重複禁止。
3. Add Fieldで項目追加。Delete Fieldは値も削除するため注意。使用中の項目は保存済みリストから先に除外する。
4. List Designerで列を選択し、Up/Downで列順を変更。Edit filtersで抽出条件（AND/OR）、Numbering & Sortingで採番と並び替えを指定。List nameを付けSave List。

### 日常操作
- Add Record：新規追加。Edit Selected：選択した行の編集。Toggle Active：退職・復職。End Dateだけでは自動退職しない。
- Active records onlyを設定した派生リストには現役者のみ表示。マスター変更はアプリ内リストに反映する。
- Delete Selected Records：誤登録を削除。確認とバックアップ後に実行。履歴とバックアップには情報が残る。
- Export Excel：現在のリストを出力。Export All Saved Lists：保存済みの全リストを出力。Review & Exportでフォルダと命名方法（Date / Version / Custom）を確認し、Confirm & Exportを押す。同名ファイルは上書きしない。Save Listは設定のみ保存。
- Export History：出力履歴、Open File、Open Folder、Copy Path。出力済みExcelは自動更新しない。
- Dashboard：件数、保存済みリスト、出力状況。Pending changesは前回出力と内容が異なることを示す。外部ファイルの手動編集を監視する機能ではない。

### データ保護
- Data Protection → Backup Database：現在のDBをバックアップ。
- Restore Database：バックアップを選択してDB全体を復元。以後の変更が失われるため注意。復元前にもバックアップする。
- Change History：行をダブルクリックして変更前後を確認。誤削除は内容を確認して再登録可能（内部IDは新規発行）。
- Reset All Data：RESETと入力して初期化。出力済みExcelとバックアップは残る。

## 保存先
- `%USERPROFILE%\MasterListData\masterlist.sqlite3`：マスター、設定、リスト、履歴。
- `%USERPROFILE%\MasterListData\Backups`：手動・削除等のバックアップ。項目変更時の旧形式バックアップはMasterListData直下。
- `%USERPROFILE%\MasterListExports`：Excel出力の初期フォルダ（変更可能）。

## 注意事項
DBは暗号化されていない。個人情報を含むDB・履歴・バックアップ・Excelのアクセス権と保管期間を管理する。実データをGitHubに公開しない。複数人同時編集、認証、個別Undoは未対応。WindowsでのEXEビルドと配布先テストは未実施。

## 技術構成
Python / Tkinter・ttk / SQLite / openpyxl / PyInstaller（配布用）。v0.7はv0.6のデータ形式を維持し、左ナビゲーションと配色を刷新。

## 動作確認

`samples/Sample_Master.xlsx` は架空の職員7名のテストデータです。空のデータベースに取り込み、Teacher ID（サンプルExcelの職員IDに相当する列）を必須・一意、CentreをChoice（IID, MSK）に設定してください。List Designerで任意の列を選択し、絞り込み・採番・保存・Excel出力を確認できます。既存のデータベースがある場合は、初期化せずバックアップや別のWindowsユーザー環境で検証してください。

配布用EXEはWindows上でBuild_EXE.batを実行して作成し、必要に応じてGitHub Releasesへ添付してください。このソース配布セットにはEXE、実データ、DB、バックアップは含めていません。
