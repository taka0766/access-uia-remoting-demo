# Access UI Automation Remoting Demo

別の Windows PC から PowerShell Remoting で起動先 PC の対話型タスクを開始し、Microsoft Access の OK ダイアログを操作して Access の終了結果を回収するサンプルです。Accessの標準モーダルダイアログは対象プロセスのネイティブウィンドウとして特定して操作し、見つからない場合はUI Automationによる検索も試します。

## 構成

```text
access-uia-remoting-demo/
├── access/
│   ├── AccessUiaDemo.accdb
│   └── frmStartup.vba
├── scripts/
│   ├── source/
│   │   └── invoke-access-uia-demo.ps1
│   └── target/
│       └── click-access-ok.ps1
├── .gitignore
└── README.md
```

`access/AccessUiaDemo.accdb` は起動フォーム `frmStartup` を含む検証用データベースです。フォームのコードは `access/frmStartup.vba` にテキストでも保存しています。フォームが開くと OK のメッセージを表示し、OK 押下後に Access を終了します。

## ローカルでの動作確認

まず、起動先 PC のサインイン中のデスクトップで、Accessをすべて閉じた状態にします。リポジトリのルートから、Accessファイルとターゲットスクリプトを配置します。

```powershell
New-Item -ItemType Directory -Path C:\AccessUiaDemo -Force
Copy-Item .\access\AccessUiaDemo.accdb C:\AccessUiaDemo\
Copy-Item .\scripts\target\click-access-ok.ps1 C:\AccessUiaDemo\
```

配置先のフォルダーからスクリプトを実行します。`RunId`は実行ごとに生成するGUIDです。

```powershell
Set-Location C:\AccessUiaDemo
$runId = [guid]::NewGuid().ToString()
.\click-access-ok.ps1 -RunId $runId
Get-Content ".\logs\$runId\result.json" -Raw
```

このスクリプトはAccessを起動し、表示されたダイアログを操作してからAccessの終了を待ちます。終了後にプロンプトへ戻ります。成功時は結果JSONで`status`が`succeeded`、`okClicked`と`accessExited`が`true`になります。

## 2 台の役割と配置

### 起動先 PC

1. Microsoft Access がインストールされ、対象ユーザーがデスクトップにサインインしていることを確認します。画面操作を行うため、画面ロック中やサインアウト中は実行できません。
2. `C:\AccessUiaDemo` を作成し、次のファイルを配置します。
   - `access/AccessUiaDemo.accdb` → `C:\AccessUiaDemo\AccessUiaDemo.accdb`
   - `scripts/target/click-access-ok.ps1` → `C:\AccessUiaDemo\click-access-ok.ps1`
3. PowerShell Remoting を有効にし、起動元 PC から接続できるようにします。組織の認証・ファイアウォール設定に従ってください。

### 起動元 PC

Windows PowerShell 5.1 以降を使用し、起動元 PC にあるリポジトリから実行します。

```powershell
.\scripts\source\invoke-access-uia-demo.ps1 -ComputerName 'ACCESS-PC'
```

実行ごとにRunIdが生成されます。完了すると、起動元にターゲット側の結果オブジェクトが返されます。結果が作られない場合、起動元は既定で最大180秒待ちます。

接続に資格情報が必要な場合は、起動元で適切な PowerShell Remoting セッション／認証を確立してから実行してください。スクリプトは起動先へのタスク登録時に接続ユーザーの対話型ログオンを指定します。起動元と起動先でユーザー名が同一とは限らない環境では、起動先の資格情報とタスク実行ユーザーを個別に設定する運用に調整してください。

リモートの配置先を変更する場合:

```powershell
.\scripts\source\invoke-access-uia-demo.ps1 `
    -ComputerName 'ACCESS-PC' `
    -RemoteRoot 'D:\Samples\AccessUiaDemo' `
    -TimeoutSeconds 180
```

## OK ダイアログの検出方法

ターゲットスクリプトは、まずWindowsのネイティブウィンドウ情報を使ってAccessの標準モーダルダイアログを探します。ネイティブ検索で見つからない場合は、UI Automationの要素ツリーも調べます。この順序は、今回のAccess環境ではUIA検索がOKボタンを見つけられず、ネイティブ検索では特定できたためです。

ネイティブ検索では、今回起動したAccessのプロセスID、表示中であること、標準ダイアログのウィンドウクラス`#32770`、ダイアログタイトル`Access UI Automation Demo`を確認します。そのダイアログ内で同じAccessプロセスが所有する表示中の`Button`クラス、名前`OK`のボタンを特定し、ウィンドウハンドルに`BM_CLICK`を送ります。画面上の固定座標には依存しません。

ダイアログのタイトルやボタン表示を変更・翻訳した場合は、ターゲットスクリプトの照合条件も実際の表示に合わせて変更してください。

## 成功条件とログ

成功すると起動元に `status: succeeded` の結果オブジェクトが表示されます。起動先では各実行について以下を保存します。

```text
C:\AccessUiaDemo\logs\<実行ID>\target.log
C:\AccessUiaDemo\logs\<実行ID>\result.json
```

`result.json` の`status`が`succeeded`で、`okClicked`と`accessExited`がどちらも`true`であることを確認してください。`target.log`には起動したAccessのPID、ダイアログ検出方法、押下・終了の状態が記録されます。`Found the Access OK button by native window handle`はネイティブ検索でボタンを見つけた記録です。UIAスキャンが`OK buttons=0`でも、後続のネイティブ検索で検出して成功する場合があります。

タイムアウトや失敗時は、同じRunIdの`target.log`と`result.json`を確認してください。`.gitignore`により`logs/`とAccessのロックファイルはGit管理対象外です。

## 注意事項

- このサンプルは起動先 PC の対話型デスクトップでAccessを操作します。Windowsサービスや非対話型WinRMセッション内で直接UIを操作する方式ではありません。
- 起動元の実行ユーザーには起動先での PowerShell Remoting 権限が必要です。タスク登録・開始が拒否された場合は、起動先のタスクスケジューラ権限と Remoting 設定を確認してください。
- ターゲットスクリプトはWindowsの`user32.dll`を呼び出すC#補助コードを`Add-Type`で読み込みます。組織のスクリプト署名、実行制御、動的コード生成に関するポリシーを確認してください。起動元スクリプトのタスク起動引数には`-ExecutionPolicy Bypass`が含まれるため、職場で利用する際は組織の実行ポリシーに従ってください。
- データベースは検証専用です。実データを含めず、ロックファイルや実行結果をコミットしないでください。
