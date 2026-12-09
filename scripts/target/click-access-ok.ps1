[CmdletBinding()]
param(
    # 起動元が発行した実行IDです。ログと結果を実行ごとに分けるために使います。
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^[0-9a-fA-F-]{36}$')]
    [string] $RunId,

    # Accessファイルの場所です。省略した場合は、このスクリプトと同じフォルダーを使います。
    [string] $AccessPath,

    # OKダイアログが表示されるまで待つ上限です。
    [int] $DialogTimeoutSeconds = 120,

    # OK押下後、Accessプロセスが終了するまで待つ上限です。
    [int] $ExitTimeoutSeconds = 30
)

# エラーを握りつぶさず、最後に失敗結果として記録できるようにします。
$ErrorActionPreference = 'Stop'
$rootPath = Split-Path -Parent $PSCommandPath
if (-not $AccessPath) {
    # 既定配置では、スクリプトの隣にあるAccessデータベースを実行対象にします。
    $AccessPath = Join-Path $rootPath 'AccessUiaDemo.accdb'
}

# この実行専用のログ・結果ファイルの場所を決めます。
$logsPath = Join-Path $rootPath 'logs'
$runPath = Join-Path $logsPath $RunId
$resultPath = Join-Path $runPath 'result.json'
$logPath = Join-Path $runPath 'target.log'
$accessProcess = $null
$okClicked = $false

# 失敗を既定値にし、各処理の完了を確認できた時点で成功へ更新します。
$result = [ordered]@{
    runId = $RunId
    status = 'failed'
    startedAt = [DateTime]::UtcNow.ToString('o')
    completedAt = $null
    computerName = $env:COMPUTERNAME
    accessPath = $AccessPath
    okClicked = $false
    accessExited = $false
    processId = $null
    error = $null
}

# 実行IDごとのフォルダーを先に作り、開始時点から診断情報を記録できるようにします。
New-Item -ItemType Directory -Path $runPath -Force | Out-Null

function Write-RunLog {
    param([Parameter(Mandatory = $true)][string] $Message)

    # UTC時刻を付けて、別PC間でも時系列を比較しやすくします。
    $line = '{0} {1}' -f [DateTime]::UtcNow.ToString('o'), $Message
    Add-Content -LiteralPath $logPath -Value $line -Encoding UTF8
}

# WindowsのネイティブなモーダルダイアログをHWNDで探して操作する補助APIです。
# スクリプトを同じPowerShellプロセスで再実行した場合の型重複登録を避けます。
if (-not ('AccessDialogWin32' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;

public static class AccessDialogWin32 {
    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    // デスクトップ上のトップレベルウィンドウを列挙します。
    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

    // 指定ダイアログに属する子ウィンドウ（ボタンなど）を列挙します。
    [DllImport("user32.dll")]
    private static extern bool EnumChildWindows(IntPtr hWnd, EnumWindowsProc callback, IntPtr lParam);

    // 各ウィンドウの所有プロセスを調べ、今回起動したAccessだけに対象を絞ります。
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    // ダイアログタイトルとボタン名を照合するため、ウィンドウの表示文字列を取得します。
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr hWnd, StringBuilder text, int maxCount);

    // 標準ダイアログとボタンをクラス名で識別します。
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, StringBuilder className, int maxCount);

    // 非表示ウィンドウを誤操作しないよう、表示状態を確認します。
    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    // 特定したボタンにBM_CLICKを送信し、通常のボタン押下処理を実行させます。
    [DllImport("user32.dll")]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint message, IntPtr wParam, IntPtr lParam);

    // HWNDからウィンドウタイトルを読み取ります。
    private static string ReadWindowText(IntPtr hWnd) {
        var text = new StringBuilder(512);
        GetWindowText(hWnd, text, text.Capacity);
        return text.ToString();
    }

    // HWNDからWindowsコントロールのクラス名を読み取ります。
    private static string ReadClassName(IntPtr hWnd) {
        var className = new StringBuilder(256);
        GetClassName(hWnd, className, className.Capacity);
        return className.ToString();
    }

    // PID、標準ダイアログのクラス名、タイトル、子ボタンを照合し、
    // 対象Accessが表示したOKボタンのHWNDだけを返します。
    public static IntPtr FindOkButton(uint targetProcessId, string expectedDialogTitle) {
        var result = IntPtr.Zero;
        EnumWindows((window, lParam) => {
            uint processId;
            GetWindowThreadProcessId(window, out processId);
            // 他アプリや非表示のウィンドウを操作しないよう、候補を厳密に絞ります。
            if (processId != targetProcessId || !IsWindowVisible(window) ||
                ReadClassName(window) != "#32770" ||
                ReadWindowText(window) != expectedDialogTitle) {
                return true;
            }

            EnumChildWindows(window, (child, childLParam) => {
                uint childProcessId;
                GetWindowThreadProcessId(child, out childProcessId);
                // ダイアログの中でも、同じAccessプロセスが所有する表示中のOKボタンだけを選びます。
                if (childProcessId == targetProcessId && IsWindowVisible(child) &&
                    ReadClassName(child) == "Button" && ReadWindowText(child) == "OK") {
                    result = child;
                    return false;
                }
                return true;
            }, IntPtr.Zero);

            return result == IntPtr.Zero;
        }, IntPtr.Zero);
        return result;
    }
}
'@
}

try {
    # Access起動前にデータベースの存在を確認し、わかりやすいエラーにします。
    if (-not (Test-Path -LiteralPath $AccessPath -PathType Leaf)) {
        throw "Access database not found: $AccessPath"
    }

    # Officeの一般的なインストール先を確認し、見つからなければPATHから探します。
    $accessCandidates = @(
        (Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\MSACCESS.EXE')
    )
    if (${env:ProgramFiles(x86)}) {
        $accessCandidates += Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\MSACCESS.EXE'
    }
    $accessExecutable = $accessCandidates |
        Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } |
        Select-Object -First 1
    if (-not $accessExecutable) {
        $accessCommand = Get-Command 'MSACCESS.EXE' -ErrorAction SilentlyContinue
        if ($accessCommand) {
            $accessExecutable = $accessCommand.Source
        }
    }
    if (-not $accessExecutable) {
        throw 'Microsoft Access (MSACCESS.EXE) could not be found.'
    }

    # UIAフォールバックでも標準のAutomationElementとパターンを使えるようにします。
    Add-Type -AssemblyName UIAutomationClient
    Add-Type -AssemblyName UIAutomationTypes

    # 起動したプロセスを保持してPIDと終了状態を追跡します。
    Write-RunLog "Starting Access: $AccessPath"
    $accessProcess = Start-Process -FilePath $accessExecutable -ArgumentList @("`"$AccessPath`"") -PassThru
    $result.processId = $accessProcess.Id
    Write-RunLog "Access process ID: $($accessProcess.Id)"

    # ダイアログ表示を待つ期限を設定し、起動失敗時に無期限待ちしないようにします。
    $deadline = [DateTime]::UtcNow.AddSeconds($DialogTimeoutSeconds)
    $lastScanLogTime = [DateTime]::MinValue
    $loggedUnsupportedButton = $false

    while ([DateTime]::UtcNow -lt $deadline) {
        $accessProcess.Refresh()
        if ($accessProcess.HasExited) {
            # ダイアログを確認する前にAccessが終了した場合は成功扱いにしません。
            throw 'Access exited before the OK button was detected.'
        }

        # AccessのMsgBoxはUIAツリー上で見つからない環境があるため、
        # まず対象Accessの標準ダイアログをネイティブHWNDで探します。
        $nativeOkButton = [AccessDialogWin32]::FindOkButton(
            [uint32]$accessProcess.Id,
            'Access UI Automation Demo'
        )
        if ($nativeOkButton -ne [IntPtr]::Zero) {
            Write-RunLog "Found the Access OK button by native window handle: $nativeOkButton"
            # 画面座標ではなく、検証済みの対象ボタンHWNDにBM_CLICKを送ります。
            [void][AccessDialogWin32]::SendMessage($nativeOkButton, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
            $okClicked = $true
            break
        }

        # ネイティブ検索で見つからない場合は、UI Automationの要素ツリーも調べます。
        $windows = [System.Windows.Automation.AutomationElement]::RootElement.FindAll(
            [System.Windows.Automation.TreeScope]::Children,
            [System.Windows.Automation.Condition]::TrueCondition
        )
        $matchingWindowCount = 0
        $matchingButtonCount = 0
        foreach ($window in $windows) {
            if ($window.Current.ProcessId -ne $accessProcess.Id) {
                # Access以外のウィンドウにある同名ボタンを誤操作しないよう除外します。
                continue
            }

            $matchingWindowCount++
            # UIAの条件式検索では要素が取れない環境があったため列挙後に属性を確認します。
            $items = $window.FindAll(
                [System.Windows.Automation.TreeScope]::Descendants,
                [System.Windows.Automation.Condition]::TrueCondition
            )
            foreach ($item in $items) {
                if ($item.Current.ControlType -ne [System.Windows.Automation.ControlType]::Button -or
                    $item.Current.Name -ne 'OK' -or
                    $item.Current.ProcessId -ne $accessProcess.Id) {
                    continue
                }

                $matchingButtonCount++
                $invokePattern = $null
                # UIAがInvokePatternを提供しているボタンは、その標準操作で押します。
                if ($item.TryGetCurrentPattern(
                    [System.Windows.Automation.InvokePattern]::Pattern,
                    [ref]$invokePattern
                )) {
                    $invokePattern.Invoke()
                    $okClicked = $true
                    break
                }

                if (-not $loggedUnsupportedButton) {
                    Write-RunLog 'Matched an OK button, but it does not support InvokePattern.'
                    $loggedUnsupportedButton = $true
                }
            }

            if ($okClicked) {
                break
            }
        }

        if ($okClicked) {
            break
        }

        # 待ち時間中の状態を10秒ごとに記録し、どこで検出に失敗したか追えるようにします。
        if (([DateTime]::UtcNow - $lastScanLogTime).TotalSeconds -ge 10) {
            Write-RunLog "UI Automation scan: processId=$($accessProcess.Id), windows=$matchingWindowCount, OK buttons=$matchingButtonCount."
            $lastScanLogTime = [DateTime]::UtcNow
        }

        # Accessの起動・フォーム表示に時間がかかる場合に備え、短い間隔で再探索します。
        Start-Sleep -Milliseconds 500
    }

    if (-not $okClicked) {
        # 期限までにボタンを押せなかった事実を結果に残します。
        throw "Timed out after $DialogTimeoutSeconds seconds waiting for the Access OK button."
    }
    $result.okClicked = $true
    Write-RunLog 'Clicked the Access OK button.'

    # 押下だけで成功にせず、Accessプロセスの終了も別途確認します。
    $accessProcess.Refresh()
    if (-not $accessProcess.HasExited -and
        -not $accessProcess.WaitForExit($ExitTimeoutSeconds * 1000)) {
        throw "Access did not exit within $ExitTimeoutSeconds seconds after clicking OK."
    }
    $result.accessExited = $true
    $result.status = 'succeeded'
    Write-RunLog 'Access exited successfully.'
}
catch {
    # 例外の内容をログとresult.jsonの両方に残し、失敗理由を呼び出し元で確認できるようにします。
    $result.error = $_.Exception.Message
    Write-RunLog "ERROR: $($result.error)"
}
finally {
    # 成功・失敗どちらでも完了時刻と最終状態を結果ファイルへ保存します。
    $result.completedAt = [DateTime]::UtcNow.ToString('o')
    $temporaryResultPath = "$resultPath.tmp"

    # 一時ファイルへ書いてから置き換え、書き込み途中のJSONを読み取られないようにします。
    $result | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $temporaryResultPath -Encoding UTF8
    Move-Item -LiteralPath $temporaryResultPath -Destination $resultPath -Force
}
