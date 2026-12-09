[CmdletBinding()]
param(
    # 起動先PCを指定します。PowerShell Remotingで接続できる名前が必要です。
    [Parameter(Mandatory = $true)]
    [string] $ComputerName,

    # 起動先PCでデータベース、ターゲットスクリプト、ログを置くフォルダーです。
    [string] $RemoteRoot = 'C:\AccessUiaDemo',

    # 起動元が結果ファイルを待つ最大秒数です。
    [ValidateRange(1, 600)]
    [int] $TimeoutSeconds = 180
)

# 予期しないPowerShellエラーを成功扱いにせず、呼び出し元へ伝えます。
$ErrorActionPreference = 'Stop'

# 1回の実行を一意に識別し、タスク名と結果フォルダーの衝突を防ぎます。
$runId = [Guid]::NewGuid().ToString()
$taskName = "AccessUiaDemo-$runId"

# 起動先に配置したターゲットスクリプトと、実行結果の回収先を組み立てます。
$remoteResultPath = Join-Path (Join-Path (Join-Path $RemoteRoot 'logs') $runId) 'result.json'
$targetScriptPath = Join-Path $RemoteRoot 'click-access-ok.ps1'

# 結果ファイルが作られない場合に、起動元が待ち続けないよう期限を設けます。
$deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
$taskCreated = $false

try {
    # WinRMセッションは非対話型なので、画面操作を行うターゲット処理は
    # 起動先ユーザーの対話型ログオンで動くタスクとして登録・開始します。
    Invoke-Command -ComputerName $ComputerName -ErrorAction Stop -ScriptBlock {
        param($TaskName, $ScriptPath, $RunId, $TimeoutSeconds)

        $ErrorActionPreference = 'Stop'
        # ファイルがない状態でタスクだけ登録するのを防ぎます。
        if (-not (Test-Path -LiteralPath $ScriptPath -PathType Leaf)) {
            throw "Target script not found: $ScriptPath"
        }

        # Remoting接続中のユーザーを対話型タスクの実行ユーザーにします。
        $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        $powershellExe = Join-Path $PSHOME 'powershell.exe'
        $arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" -RunId "{1}"' -f $ScriptPath, $RunId
        $action = New-ScheduledTaskAction -Execute $powershellExe -Argument $arguments
        $principal = New-ScheduledTaskPrincipal -UserId $identity -LogonType Interactive -RunLevel Limited

        # ターゲット側のダイアログ待ちより少し長い上限をタスクにも設定します。
        $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Seconds ($TimeoutSeconds + 60))

        # RunIdごとの一時タスクを登録し、起動先デスクトップでターゲット処理を開始します。
        Register-ScheduledTask -TaskName $TaskName -Action $action -Principal $principal -Settings $settings -Force | Out-Null
        Start-ScheduledTask -TaskName $TaskName
    } -ArgumentList $taskName, $targetScriptPath, $runId, $TimeoutSeconds
    $taskCreated = $true

    # ターゲット側は完了時にresult.jsonを作るため、そのファイルを定期的に確認します。
    do {
        $resultJson = Invoke-Command -ComputerName $ComputerName -ErrorAction Stop -ScriptBlock {
            param($Path)
            if (Test-Path -LiteralPath $Path -PathType Leaf) {
                Get-Content -LiteralPath $Path -Raw
            }
        } -ArgumentList $remoteResultPath

        if ($resultJson) {
            $result = $resultJson | ConvertFrom-Json
            # 別実行の結果を誤って成功扱いしないよう、RunIdを照合します。
            if ($result.runId -ne $runId) {
                throw "Received a result for an unexpected run ID: $($result.runId)"
            }
            # ターゲット側の失敗を起動元にも明示的に伝えます。
            if ($result.status -ne 'succeeded') {
                throw "Target run failed: $($result.error)"
            }
            $result
            return
        }

        # タイムアウト時は、確認すべき起動先の結果ファイル位置をエラーに含めます。
        if ([DateTime]::UtcNow -ge $deadline) {
            throw "Timed out after $TimeoutSeconds seconds waiting for the target result. Check $remoteResultPath on $ComputerName."
        }

        # 短い間隔でリモートへ問い合わせ続けないよう、次の確認まで待ちます。
        Start-Sleep -Seconds 2
    } while ($true)
}
finally {
    # 成否にかかわらず、一時タスクが残らないよう後片付けします。
    if ($taskCreated) {
        Invoke-Command -ComputerName $ComputerName -ErrorAction Continue -ScriptBlock {
            param($TaskName)
            Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
        } -ArgumentList $taskName | Out-Null
    }
}
