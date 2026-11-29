# MasterList Manager v0.8

MasterList Managerは、複数のExcelリストを一元管理し、データの更新・抽出・出力を効率化するWindows向けデスクトップアプリケーションです。利用者が管理項目や入力形式、抽出条件を自由に設定できるため、職員・顧客・取引先・資産管理など、さまざまな業務に活用できます。

個人利用および共有ワークスペースによる交代制の共同管理に対応しています。企業の共有ネットワーク環境における動作検証は今後の課題とします。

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

## 共有ワークスペース（v0.8）

初めて利用する場合は、架空データで検証すること。共有先にはIT部門が承認したSMBネットワーク共有フォルダを使用する。OneDrive、SharePoint、Dropbox等の同期フォルダ、複数人によるSQLite直接編集は禁止。フォルダ名による簡易判定は同期環境を完全に検出できない。

1. 起動画面で Local workspace を選べば、従来の個人用DBを利用できる。
2. 代表者は Create shared workspace を選択し、専用の空の共有フォルダと作業者名を指定する。既存の個人用DBを移行する場合のみ Copy existing local data にチェックする（マスター、履歴、設定を含むため共有許可を確認）。新規の場合はExcelを取り込む。
3. 他の職員は同じフォルダを Open shared workspace — edit で開く。先に他者が編集中なら開始できない。Read only は公開済みデータの取得時点の閲覧専用コピーであり、編集中の変更は見えない。
4. 編集モードでは各PCのローカルコピーに保存される。Save & Release で Yes を選ぶと共有先の旧版をバックアップし、新版を公開して終了する。No は共有先に反映せず編集権を解除する。Cancel は編集を継続する。
5. 次の職員は起動し直して最新版を取得する。複数のマスターは別々の共有フォルダで管理できる。切り替えはアプリの再起動で行う。

### 安全性と運用上の制限
- ロックは共有フォルダの `.masterlist-edit.lock` ディレクトリで管理する。正常終了まで解除しない。共有DBのハッシュが変わった場合は公開を拒否する。共有ファイルを他のアプリで変更しない。
- 共有先の `Backups` に公開前のDBが残る。作業中のコピーやローカルバックアップは `%USERPROFILE%\MasterListData\Workspaces\<session ID>` に残る。個人情報の保管期間とアクセス権を管理する。
- 異常終了・通信切断時はロックが残る場合がある。自動解除は行わない。管理担当者が作業PCの終了・共有DBの状態・ローカル作業コピーを確認し、退避してから必要に応じてロックを手動解除する。未公開作業の自動復旧は未実装。共有DBを安易に上書きしない。公開処理が失敗したと表示された場合も、共有側の状態を確認する。
- 作業者名は自己申告で認証ではない。変更履歴に記録するが、旧履歴の作業者は不明。共有フォルダへのアクセス権は組織側で管理する。
- Excel出力は共有DB公開とは独立した処理であり、公開を取り消しても出力済みExcelは残る。他者と共有するExcelは承認済みの共有出力先に保存する。個人PCの出力パスは他の職員から開けない場合がある。
- Windows/SMBの実環境、通信切断、アクセス制御、EXE配布は未検証。試験版として扱い、本番の職員情報は検証完了まで使用しない。

## 保存先
- `%USERPROFILE%\MasterListData\masterlist.sqlite3`：マスター、設定、リスト、履歴。
- `%USERPROFILE%\MasterListData\Backups`：手動・削除等のバックアップ。項目変更時の旧形式バックアップはMasterListData直下。
- `%USERPROFILE%\MasterListExports`：Excel出力の初期フォルダ（変更可能）。

## 注意事項
DBは暗号化されていない。個人情報を含むDB・履歴・バックアップ・Excelのアクセス権と保管期間を管理する。実データをGitHubに公開しない。複数人同時編集、認証、個別Undoは未対応。共有機能はWindowsの実際のSMB共有環境で未検証。WindowsでのEXEビルドと配布先テストは未実施。

## 技術構成
Python / Tkinter・ttk / SQLite / openpyxl / PyInstaller（配布用）。v0.8はv0.7の機能を維持し、共有ワークスペースと作業者名の記録を追加。

## 動作確認

`samples/Sample_Master.xlsx` は架空の職員7名のテストデータです。空のデータベースに取り込み、Teacher IDを必須・一意、CentreをChoice（IID, MSK）に設定してください。List Designerで任意の列を選択し、絞り込み・採番・保存・Excel出力を確認できます。既存のデータベースがある場合は、初期化せずバックアップや別のWindowsユーザー環境で検証してください。

配布用EXEはWindows上でBuild_EXE.batを実行して作成し、必要に応じてGitHub Releasesへ添付してください。このソース配布セットにはEXE、実データ、DB、バックアップは含めていません。
