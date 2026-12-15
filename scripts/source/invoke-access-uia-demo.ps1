[CmdletBinding(DefaultParameterSetName = 'Remote')]
param(
    # 起動先PCを指定します。PowerShell Remotingで接続できる名前が必要です。
    [Parameter(Mandatory = $true, ParameterSetName = 'Remote')]
    [string] $ComputerName,

    [Parameter(Mandatory = $true, ParameterSetName = 'Local')]
    [switch] $Local,

    # 起動先PCでデータベース、ターゲットスクリプト、ログを置くフォルダーです。
    [string] $RemoteRoot = 'C:\AccessUiaDemo',

    # 起動元が結果ファイルを待つ最大秒数です。
    [ValidateRange(1, 600)]
    [int] $TimeoutSeconds = 180,

    [ValidateRange(1, 600)]
    [int] $DialogTimeoutSeconds = 120,

    [ValidateRange(1, 600)]
    [int] $ExitTimeoutSeconds = 30
)

# 予期しないPowerShellエラーを成功扱いにせず、呼び出し元へ伝えます。
$ErrorActionPreference = 'Stop'

# ComputerName を省略した Invoke-Command は現在のプロセスで実行する。
$connection = @{}
if ($PSCmdlet.ParameterSetName -eq 'Local') {
    if (-not $Local) { throw 'Specify -Local or -ComputerName.' }
    $ComputerName = $env:COMPUTERNAME
} else {
    $connection.ComputerName = $ComputerName
}

# 1回の実行を一意に識別し、タスク名と結果フォルダーの衝突を防ぎます。
$runId = [Guid]::NewGuid().ToString()
$taskName = "AccessUiaDemo-$runId"

# 起動先に配置したターゲットスクリプトと、実行結果の回収先を組み立てます。
$remoteResultPath = Join-Path (Join-Path (Join-Path $RemoteRoot 'logs') $runId) 'result.json'
$targetScriptPath = Join-Path $RemoteRoot 'click-access-ok.ps1'

# 結果ファイルが作られない場合に、起動元が待ち続けないよう期限を設けます。
$taskCreated = $false

try {
    # WinRMセッションは非対話型なので、画面操作を行うターゲット処理は
    # 起動先ユーザーの対話型ログオンで動くタスクとして登録・開始します。
    $initialLastRunTime = Invoke-Command @connection -ErrorAction Stop -ScriptBlock {
        param($TaskName, $ScriptPath, $RunId, $DialogTimeoutSeconds, $ExitTimeoutSeconds)

        $ErrorActionPreference = 'Stop'
        # ファイルがない状態でタスクだけ登録するのを防ぎます。
        if (-not (Test-Path -LiteralPath $ScriptPath -PathType Leaf)) {
            throw "Target script not found: $ScriptPath"
        }

        # Remoting接続中のユーザーを対話型タスクの実行ユーザーにします。
        $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        $powershellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" -RunId "{1}" -DialogTimeoutSeconds {2} -ExitTimeoutSeconds {3}' -f
            $ScriptPath, $RunId, $DialogTimeoutSeconds, $ExitTimeoutSeconds
        $action = New-ScheduledTaskAction -Execute $powershellExe -Argument $arguments
        $principal = New-ScheduledTaskPrincipal -UserId $identity -LogonType Interactive -RunLevel Limited

        # ターゲット側のダイアログ待ちより少し長い上限をタスクにも設定します。
        $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (
            New-TimeSpan -Seconds ($DialogTimeoutSeconds + $ExitTimeoutSeconds + 60)
        )

        # RunIdごとの一時タスクを登録し、起動先デスクトップでターゲット処理を開始します。
        Register-ScheduledTask -TaskName $TaskName -Action $action -Principal $principal -Settings $settings -Force | Out-Null
        try {
            $initialLastRunTime = (Get-ScheduledTaskInfo -TaskName $TaskName).LastRunTime
            Start-ScheduledTask -TaskName $TaskName
            $initialLastRunTime
        }
        catch {
            Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction Continue
            throw
        }
    } -ArgumentList $taskName, $targetScriptPath, $runId, $DialogTimeoutSeconds, $ExitTimeoutSeconds
    $taskCreated = $true
    $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)

    # ターゲット側は完了時にresult.jsonを作るため、そのファイルを定期的に確認します。
    do {
        $taskStatus = Invoke-Command @connection -ErrorAction Stop -ScriptBlock {
            param($Path, $TaskName, $InitialLastRunTime)
            $info = Get-ScheduledTaskInfo -TaskName $TaskName -ErrorAction Stop
            $state = (Get-ScheduledTask -TaskName $TaskName -ErrorAction Stop).State.ToString()
            $resultJson = $null
            if (Test-Path -LiteralPath $Path -PathType Leaf -ErrorAction Stop) {
                $resultJson = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
            }
            [pscustomobject]@{
                State = $state
                HasRun = $info.LastRunTime -ne $InitialLastRunTime
                LastTaskResult = $info.LastTaskResult
                ResultJson = $resultJson
            }
        } -ArgumentList $remoteResultPath, $taskName, $initialLastRunTime

        if ($taskStatus.ResultJson) {
            $result = $taskStatus.ResultJson | ConvertFrom-Json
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

        if ($taskStatus.HasRun -and $taskStatus.State -in 'Ready', 'Disabled') {
            throw "Target task finished without writing $remoteResultPath on $ComputerName. LastTaskResult=$($taskStatus.LastTaskResult)."
        }

        # タイムアウト時は、確認すべき起動先の結果ファイル位置をエラーに含めます。
        if ([DateTime]::UtcNow -ge $deadline) {
            if (-not $taskStatus.HasRun -and $taskStatus.State -ne 'Running') {
                throw "Target task did not start on $ComputerName within $TimeoutSeconds seconds. State=$($taskStatus.State), LastTaskResult=$($taskStatus.LastTaskResult)."
            }
            throw "Timed out after $TimeoutSeconds seconds waiting for the target result. Check $remoteResultPath on $ComputerName."
        }

        # 短い間隔でリモートへ問い合わせ続けないよう、次の確認まで待ちます。
        Start-Sleep -Seconds 2
    } while ($true)
}
finally {
    # 成否にかかわらず、一時タスクが残らないよう後片付けします。
    if ($taskCreated) {
        Invoke-Command @connection -ErrorAction Continue -ScriptBlock {
            param($TaskName)
            Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
        } -ArgumentList $taskName | Out-Null
    }
}
