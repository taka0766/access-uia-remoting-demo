# Access UI Automation Remoting Demo

別の Windows PC から PowerShell Remoting で起動先 PC の対話型タスクを開始し、Accessで作成したモーダルフォームで色を選択し、表示を確認してからOKを押し、Accessの終了結果を回収するサンプルです。

## 構成

```text
access-uia-remoting-demo/
├── access/
│   ├── AccessUiaDemo.accdb
│   ├── frmStartup.vba
│   └── frmOkDialog.vba
├── scripts/
│   ├── source/
│   │   └── invoke-access-uia-demo.ps1
│   └── target/
│       └── click-access-ok.ps1
├── .gitignore
└── README.md
```

`AccessUiaDemo.accdb`には`frmStartup`と`frmOkDialog`が含まれます。AccessフォームのVBAはレビューしやすいように`.vba`ファイルにも保存しています。データベース内のコードを変更した場合は、対応するテキストファイルも同期してください。

## フォームの動作

1. Access起動時に`frmStartup.Form_Load`が実行されます。
2. `frmStartup`は`frmOkDialog`を`acDialog`で開きます。モーダルフォームが閉じるまで`Form_Load`は待機します。
3. ターゲットスクリプトはAccessのプロセスIDに加え、モーダルフォームのクラス`OFormPopup`・タイトルと、その配下にあるボタン名を照合します。これはUiPath側で確認したウィンドウ／ボタンのセレクターに合わせた検索です。
4. OKボタンを特定し、フォームが前面にあることを確認したら、PowerShell の UI Automation（UIA）でコンボボックス `cboColor`（Red / Green / Blue）を特定します。別のコントロールにフォーカスがある場合は Tab で移動し、毎回 `HasKeyboardFocus` を確認します。対象が一意に決まらない場合や、10回以内に移動できない場合は停止します。フォーカス確認後に F4 で一覧を開き、↓ → ↓ で2番目の `Green` を選び、Tab で確定します。文字キーの入力は無効です。リスト外の値を貼り付けても確定時に取り消します。フォームのタイトルに `Access UI Automation Demo - Selected: Green` と表示されたことをUI Automationで確認できた場合だけクリックします。未選択のままOKを押してもフォームは閉じません。
5. OKボタンがUIAに公開されている場合は、UIAで取得したボタン矩形の中央に実マウス入力を送ります。座標は実行時に取得し、固定値としては持ちません。
6. UIAで候補を取得できない場合は、同じフォームをActive Accessibilityで探索し、名前が一致する押しボタンを探します。候補が一つに決まれば、その矩形の中央が対象ボタンに当たることを確認してからクリックします。どちらでも候補を取得できない場合は、タイムアウトまで再探索します。
7. `cmdOK_Click`がモーダルフォームを閉じると`Form_Load`に制御が戻り、Accessが終了します。
7. ターゲットスクリプトはAccessプロセスの終了を確認し、`result.json`を出力します。

このサンプルは、Accessのフォームとして作ったモーダル画面を対象にします。クリック位置はUIAまたはActive Accessibilityから毎回取得します。どちらの方式でも対象ボタンを取得できない場合は、診断ログとタイムアウト結果を出します。起動先PCの対話型デスクトップが利用可能である必要があります。

## 1台でタスクスケジューラ経由の動作を確認する

起動先の配置手順に従い、`C:\AccessUiaDemo` にデータベースとターゲットスクリプトを置きます。既存のデータベースを使う場合は上書きせず、`scripts/source/invoke-access-uia-demo.ps1` も同じフォルダーにコピーします。WinRM の有効化は不要です。

デスクトップにサインインしたユーザーで、Accessをすべて閉じ、画面ロックを解除して実行します。実行中はマウスを自動操作するので、操作せずに待ってください。

```powershell
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File C:\AccessUiaDemo\invoke-access-uia-demo.ps1 -Local
```

`-Local` はタスクの登録・監視・削除を手元のPCで行います。`-ComputerName` とは併用できません。タスクはリモート実行時と同じく `Interactive` で起動します。別の配置先は `-RemoteRoot` で指定できます。

`C:\AccessUiaDemo\logs\<RunId>\target.log` でタスクのログオン方式、Explorer・PowerShell・AccessのセッションID、PowerShellのデスクトップ名、前面ウィンドウとボタンの探索結果を確認できます。過去のログを保護するため、使用済みのRunIdでターゲットを直接実行するとエラーになります。

## ターゲット単体の動作確認

起動先PCのサインイン中のデスクトップで、Accessをすべて閉じてから、リポジトリのルートで以下を実行します。

```powershell
$runId = [guid]::NewGuid().ToString()
.\scripts\target\click-access-ok.ps1 `
    -RunId $runId `
    -AccessPath (Join-Path $PWD 'access\AccessUiaDemo.accdb')
Get-Content ".\scripts\target\logs\$runId\result.json" -Raw
```

`AccessPath`を省略すると、ターゲットスクリプトと同じフォルダーにある`AccessUiaDemo.accdb`を使います。この既定値は、次の配置手順で起動先に置く場合に利用します。

## 2台の役割と配置

### 起動先PC

Windows PowerShell 5.1 から起動した場合、ターゲットスクリプトは `%ProgramFiles%\PowerShell\7\pwsh.exe` があれば PowerShell 7 に処理を引き継ぎます。検証環境では 5.1 の UIA からコンボボックスを取得できなかったため、起動先には PowerShell 7 を推奨します。フォーカス判定には UIA のみを使い、対象を取得できなければキー入力を中止します。

1. Microsoft Accessがインストールされ、対象ユーザーがデスクトップにサインインしていることを確認します。画面操作を行うため、画面ロック中やサインアウト中は実行できません。
2. `C:\AccessUiaDemo`を作成し、次のファイルを配置します。
   - `access/AccessUiaDemo.accdb` → `C:\AccessUiaDemo\AccessUiaDemo.accdb`
   - `scripts/target/click-access-ok.ps1` → `C:\AccessUiaDemo\click-access-ok.ps1`
3. PowerShell Remotingを有効にし、起動元PCから接続できるようにします。組織の認証・ファイアウォール設定に従ってください。

### 起動元PC

Windows PowerShell 5.1以降を使用し、起動元PCにあるリポジトリから実行します。

```powershell
.\scripts\source\invoke-access-uia-demo.ps1 -ComputerName 'ACCESS-PC'
```

実行ごとにRunIdが生成されます。完了すると、起動元にターゲット側の結果オブジェクトが返されます。結果が作られない場合、起動元は既定で最大180秒待ちます。

接続に資格情報が必要な場合は、起動元で適切なPowerShell Remotingセッション／認証を確立してから実行してください。スクリプトは起動先へのタスク登録時に接続ユーザーの対話型ログオンを指定します。起動元と起動先でユーザー名が同一とは限らない環境では、起動先の資格情報とタスク実行ユーザーを個別に設定する運用に調整してください。

リモートの配置先を変更する場合:

```powershell
.\scripts\source\invoke-access-uia-demo.ps1 `
    -ComputerName 'ACCESS-PC' `
    -RemoteRoot 'D:\Samples\AccessUiaDemo' `
    -TimeoutSeconds 180
```

## 成功条件とログ

成功すると起動元に`status: succeeded`の結果オブジェクトが表示されます。起動先では、各実行について以下のファイルを保存します。

```text
C:\AccessUiaDemo\logs\<実行ID>\target.log
C:\AccessUiaDemo\logs\<実行ID>\result.json
```

`result.json`で`status`が`succeeded`、`selectedColor`が`Green`、`okClicked`と`accessExited`がどちらも`true`であることを確認してください。`clickMethod`にはクリック対象の特定に使った方式が記録されます。`target.log`にはAccessのPID、検出したボタン、入力送信と終了の状態が記録されます。タイムアウトや失敗時は、同じRunIdのログと結果を確認してください。`.gitignore`により`logs/`とAccessのロックファイルはGit管理対象外です。

## 注意事項

- このサンプルは起動先PCの対話型デスクトップでAccessを操作します。Windowsサービスや非対話型WinRMセッション内で直接UIを操作する方式ではありません。実マウス入力を送るため、ユーザーが別の操作で画面を切り替えるとクリック対象が変わる可能性があります。
- 起動元の実行ユーザーには起動先でのPowerShell Remoting権限が必要です。タスク登録・開始が拒否された場合は、起動先のタスクスケジューラ権限とRemoting設定を確認してください。
- 起動元スクリプトのタスク起動引数には`-ExecutionPolicy Bypass`が含まれます。職場で利用する際は組織のスクリプト署名・実行ポリシーに従ってください。
- データベースは検証専用です。実データを含めず、ロックファイルや実行結果をコミットしないでください。
