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

# Windows PowerShell 5.1 では Access の子要素が UIA に公開されない場合がある。
# ログ作成前に同じスクリプトを PowerShell 7 へ引き継ぐ。
if ($PSVersionTable.PSEdition -eq "Desktop") {
    $pwsh = Join-Path $env:ProgramFiles "PowerShell\7\pwsh.exe"
    if (Test-Path -LiteralPath $pwsh -PathType Leaf) {
        & $pwsh -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File $PSCommandPath `
            -RunId $RunId -AccessPath $AccessPath `
            -DialogTimeoutSeconds $DialogTimeoutSeconds -ExitTimeoutSeconds $ExitTimeoutSeconds
        if ($LASTEXITCODE -ne 0) { throw "PowerShell 7 failed with exit code $LASTEXITCODE." }
        return
    }
}

# この実行専用のログ・結果ファイルの場所を決めます。
$logsPath = Join-Path $rootPath 'logs'
$runPath = Join-Path $logsPath $RunId
$resultPath = Join-Path $runPath 'result.json'
$logPath = Join-Path $runPath 'target.log'

# 失敗を既定値にし、各処理の完了を確認できた時点で成功へ更新します。
$result = [ordered]@{
    runId = $RunId
    status = 'failed'
    startedAt = [DateTime]::UtcNow.ToString('o')
    completedAt = $null
    computerName = $env:COMPUTERNAME
    accessPath = $AccessPath
    selectedColor = $null
    okClicked = $false
    clickMethod = $null
    accessExited = $false
    processId = $null
    error = $null
}

# 実行IDごとのフォルダーを先に作り、開始時点から診断情報を記録できるようにします。
New-Item -ItemType Directory -Path $runPath | Out-Null

function Write-RunLog {
    param([Parameter(Mandatory = $true)][string] $Message)

    # UTC時刻を付けて、別PC間でも時系列を比較しやすくします。
    $line = '{0} {1}' -f [DateTime]::UtcNow.ToString('o'), $Message
    Add-Content -LiteralPath $logPath -Value $line -Encoding UTF8
}

function Get-UiaDescendants {
    param([System.Windows.Automation.AutomationElement] $Element)

    $Element.FindAll(
        [System.Windows.Automation.TreeScope]::Descendants,
        [System.Windows.Automation.Condition]::TrueCondition
    )
}

function Test-ColorHasFocus {
    param([System.Windows.Automation.AutomationElement] $Dialog)

    $combos = @(Get-UiaDescendants $Dialog | Where-Object {
        $info = $_.Current
        $info.ControlType -eq [System.Windows.Automation.ControlType]::ComboBox -and
            ($info.AutomationId -ceq "cboColor" -or $info.Name -cmatch "\bcboColor\b")
    })
    if ($combos.Count -ne 1) {
        throw "UIA expected one cboColor combo box, found $($combos.Count)."
    }
    $color = $combos[0].Current
    if (-not $color.IsEnabled -or $color.IsOffscreen) {
        throw "UIA cboColor is disabled or offscreen."
    }
    return $color.HasKeyboardFocus
}

function Get-ClickableUiaBounds {
    param([System.Windows.Automation.AutomationElement] $Element)

    $button = $Element.Current
    $bounds = $button.BoundingRectangle
    if ($button.IsEnabled -and -not $button.IsOffscreen -and
        -not $bounds.IsEmpty -and $bounds.Width -gt 0 -and $bounds.Height -gt 0) {
        $bounds
    }
}

function Write-RawControlTree {
    param(
        [System.Windows.Automation.AutomationElement] $Element,
        [int] $Depth = 0,
        [ref] $Remaining
    )

    if ($Remaining.Value -le 0 -or $Depth -gt 8) {
        return
    }

    $Remaining.Value--
    $current = $Element.Current
    Write-RunLog ('Raw UIA {0}{1} Name="{2}" AutomationId="{3}" ClassName="{4}"' -f
        ('  ' * $Depth), $current.ControlType.ProgrammaticName, $current.Name, $current.AutomationId, $current.ClassName)
    $walker = [System.Windows.Automation.TreeWalker]::RawViewWalker
    $child = $walker.GetFirstChild($Element)
    while ($child -and $Remaining.Value -gt 0 -and $Depth -lt 8) {
        Write-RawControlTree -Element $child -Depth ($Depth + 1) -Remaining $Remaining
        $child = $walker.GetNextSibling($child)
    }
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

    # UI AutomationでAccessフォームとボタンを特定します。
    Add-Type -AssemblyName UIAutomationClient
    Add-Type -AssemblyName UIAutomationTypes
    if (-not ('AccessUiaDemo.ModalAccessibility' -as [type])) {
        # UIAまたはAAで取得したボタン位置にマウス入力を送ります。
        $references = @((Add-Type -AssemblyName Accessibility -PassThru | Select-Object -First 1).Assembly.Location)
        $compilerOptions = @{}
        if ($PSVersionTable.PSEdition -eq 'Core') {
            $references += 'System.Runtime', 'System.Collections', 'System.Runtime.InteropServices'
            # Accessibility.dllのSystem.Runtime参照は.NET Framework向けのバージョンです。
            $compilerOptions.CompilerOptions = '/nowarn:1701'
        }
        Add-Type -ReferencedAssemblies $references @compilerOptions -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Accessibility;

namespace AccessUiaDemo {
    public static class ModalAccessibility {
        private const int Self = 0;
        private const uint ClientObjectId = 0xFFFFFFFC;
        private const int PushButtonRole = 0x2B;
        private const int UnavailableInvisibleOrOffscreen = 0x00018001;

        [StructLayout(LayoutKind.Sequential)]
        private struct Point {
            public int X;
            public int Y;
        }

        public sealed class Button {
            public readonly int Left;
            public readonly int Top;
            public readonly int Width;
            public readonly int Height;
            public readonly bool IsClickable;

            internal Button(IAccessible item, object child) {
                int state = Convert.ToInt32(item.get_accState(child));
                if ((state & UnavailableInvisibleOrOffscreen) != 0) {
                    return;
                }
                item.accLocation(out Left, out Top, out Width, out Height, child);
                IsClickable = Width > 0 && Height > 0;
            }
        }

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(
            IntPtr window, uint objectId, ref Guid interfaceId,
            [MarshalAs(UnmanagedType.Interface)] out IAccessible accessible);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleChildren(
            IAccessible parent, int firstChild, int childCount,
            [Out, MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.Struct, SizeParamIndex = 2)] object[] children,
            out int obtained);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromPoint(
            Point point, [MarshalAs(UnmanagedType.Interface)] out IAccessible accessible,
            [MarshalAs(UnmanagedType.Struct)] out object child);

        [DllImport("user32.dll")]
        private static extern IntPtr WindowFromPoint(Point point);

        [DllImport("user32.dll")]
        private static extern bool IsChild(IntPtr parent, IntPtr window);

        private static bool IsNamedButton(IAccessible item, object child, string name) {
            object role = item.get_accRole(child);
            return role is int && (int)role == PushButtonRole &&
                (String.Equals(item.get_accName(child), name, StringComparison.OrdinalIgnoreCase) ||
                 item.get_accName(child) == "OK");
        }


        public static Button[] FindButtons(IntPtr window, string name) {
            var matches = new List<Button>();
            VisitControls(window, delegate(IAccessible item, object child) {
                if (IsNamedButton(item, child, name)) matches.Add(new Button(item, child));
            });
            return matches.ToArray();
        }

        private static void VisitControls(IntPtr window, Action<IAccessible, object> visit) {
            Guid interfaceId = typeof(IAccessible).GUID;
            IAccessible root;
            Marshal.ThrowExceptionForHR(AccessibleObjectFromWindow(window, ClientObjectId, ref interfaceId, out root));
            if (root == null) {
                throw new InvalidOperationException("Access form has no accessibility root.");
            }
            int remaining = 512;
            FindChildren(root, visit, ref remaining, 0);
        }

        private static void FindChildren(IAccessible parent, Action<IAccessible, object> visit,
            ref int remaining, int depth) {
            int count = parent.accChildCount;
            if (count <= 0) {
                return;
            }
            if (count > remaining || depth >= 16) {
                throw new InvalidOperationException("Active Accessibility tree exceeded the search limit.");
            }

            var children = new object[count];
            int obtained;
            Marshal.ThrowExceptionForHR(AccessibleChildren(parent, 0, count, children, out obtained));
            remaining -= obtained;
            for (int index = 0; index < obtained; index++) {
                object child = children[index];
                var item = child as IAccessible;
                if (item != null) {
                    visit(item, Self);
                    FindChildren(item, visit, ref remaining, depth + 1);
                }
                else if (child is int && (int)child != Self) {
                    visit(parent, child);
                }
            }
        }

        public static bool IsButtonAtPoint(IntPtr dialog, string name, Button expected, int x, int y) {
            var point = new Point { X = x, Y = y };
            IntPtr window = WindowFromPoint(point);
            if (window != dialog && !IsChild(dialog, window)) {
                return false;
            }

            IAccessible item;
            object child;
            Marshal.ThrowExceptionForHR(AccessibleObjectFromPoint(point, out item, out child));
            if (item == null || !(child is int) || !IsNamedButton(item, child, name)) {
                return false;
            }
            var actual = new Button(item, child);
            return actual.IsClickable && actual.Left == expected.Left && actual.Top == expected.Top &&
                actual.Width == expected.Width && actual.Height == expected.Height;
        }
    }

    public static class ModalMouseInput {
        [StructLayout(LayoutKind.Sequential)]
        private struct MouseInputData {
            public int X;
            public int Y;
            public uint MouseData;
            public uint Flags;
            public uint Time;
            public UIntPtr ExtraInfo;
        }

        [StructLayout(LayoutKind.Explicit)]
        private struct InputUnion {
            [FieldOffset(0)]
            public MouseInputData Mouse;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct InputData {
            public uint Type;
            public InputUnion Data;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetCursorPos(int x, int y);

        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr window);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint SendInput(uint count, InputData[] inputs, int size);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        private static extern IntPtr GetThreadDesktop(uint thread);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern bool GetUserObjectInformation(IntPtr handle, int index,
            System.Text.StringBuilder name, int size, out int needed);

        public static string DesktopName() {
            var name = new System.Text.StringBuilder(256);
            int needed;
            return GetUserObjectInformation(GetThreadDesktop(GetCurrentThreadId()), 2,
                name, name.Capacity * 2, out needed) ? name.ToString() : "unknown";
        }

        public static void Click(int x, int y) {
            if (!SetCursorPos(x, y)) {
                throw new InvalidOperationException("SetCursorPos failed. Win32 error: " + Marshal.GetLastWin32Error());
            }

            var inputs = new InputData[2];
            inputs[0].Data.Mouse.Flags = 0x0002;
            inputs[1].Data.Mouse.Flags = 0x0004;
            var sent = SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(InputData)));
            if (sent != inputs.Length) {
                int error = Marshal.GetLastWin32Error();
                if (sent > 0) {
                    var release = new InputData[1];
                    release[0].Data.Mouse.Flags = 0x0004;
                    SendInput(1, release, Marshal.SizeOf(typeof(InputData)));
                }
                throw new InvalidOperationException("SendInput did not send both mouse events. Win32 error: " + error);
            }
        }
    }
}
'@
    }
    # 起動したプロセスを保持してPIDと終了状態を追跡します。
    Write-RunLog "Starting Access: $AccessPath"
    $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    $sessionId = [System.Diagnostics.Process]::GetCurrentProcess().SessionId
    $scriptHash = (Get-FileHash -LiteralPath $PSCommandPath).Hash
    $databaseHash = (Get-FileHash -LiteralPath $AccessPath).Hash
    $accessVersion = (Get-Item -LiteralPath $accessExecutable).VersionInfo.FileVersion
    Write-RunLog "Environment: user=$identity, session=$sessionId, Access=$accessVersion, script SHA256=$scriptHash, database SHA256=$databaseHash."
    $explorerSessions = (Get-Process explorer -ErrorAction SilentlyContinue | Select-Object -ExpandProperty SessionId -Unique) -join ','
    Write-RunLog "PowerShell PID=$PID session=$sessionId desktop=$([AccessUiaDemo.ModalMouseInput]::DesktopName()); Explorer sessions=$explorerSessions."
    try {
        $task = Get-ScheduledTask -TaskName "AccessUiaDemo-$RunId" -ErrorAction Stop
        Write-RunLog "Task: user=$($task.Principal.UserId), logon=$($task.Principal.LogonType), level=$($task.Principal.RunLevel)."
    } catch {
        Write-RunLog "Task details unavailable (direct run or query failed): $_"
    }
    $accessProcess = Start-Process -FilePath $accessExecutable -ArgumentList @("`"$AccessPath`"") -PassThru
    $result.processId = $accessProcess.Id
    Write-RunLog "Access process ID: $($accessProcess.Id), session=$($accessProcess.SessionId)"

    # ダイアログ表示を待つ期限を設定し、起動失敗時に無期限待ちしないようにします。
    $deadline = [DateTime]::UtcNow.AddSeconds($DialogTimeoutSeconds)
    $lastScanLogTime = [DateTime]::MinValue
    $loggedUnsupportedButton = $false
    $previousControlSummary = $null
    $previousAaSummary = $null
    Add-Type -AssemblyName System.Windows.Forms
    $expectedColor = "Green"
    $dialogTitle = "Access UI Automation Demo - Select color"
    $selectedTitle = "Access UI Automation Demo - Selected: $expectedColor"
    $dialogClassName = 'OFormPopup'
    $okButtonName = '詳細 セクション, OK'

    $waitingForForeground = $false
    while ([DateTime]::UtcNow -lt $deadline) {
        $accessProcess.Refresh()
        if ($accessProcess.HasExited) {
            # ダイアログを確認する前にAccessが終了した場合は成功扱いにしません。
            throw 'Access exited before the OK button was detected.'
        }

        # Accessのトップレベル要素から、対象PIDのUIA要素を探索します。
        $windows = [System.Windows.Automation.AutomationElement]::RootElement.FindAll(
            [System.Windows.Automation.TreeScope]::Children,
            [System.Windows.Automation.Condition]::TrueCondition
        )
        $matchingWindowCount = 0
        $dialogs = @{}
        $candidates = @()
        $controlSummary = @()
        try {
            foreach ($window in $windows) {
                $windowCurrent = $window.Current
                if ($windowCurrent.ProcessId -ne $accessProcess.Id) {
                    # Access以外のウィンドウにある同名ボタンを誤操作しないよう除外します。
                    continue
                }

                $matchingWindowCount++
                if ($windowCurrent.Name -eq $dialogTitle -and
                    $windowCurrent.ClassName -eq $dialogClassName) {
                    $dialogs[($window.GetRuntimeId() -join ',')] = $window
                    continue
                }
                foreach ($item in (Get-UiaDescendants $window)) {
                    $current = $item.Current
                    if ($current.Name -eq $dialogTitle -and
                        $current.ClassName -eq $dialogClassName -and
                        $current.ProcessId -eq $accessProcess.Id) {
                        $dialogs[($item.GetRuntimeId() -join ',')] = $item
                    }
                }
            }

            foreach ($dialogElement in $dialogs.Values) {
                $dialogHandle = [IntPtr]$dialogElement.Current.NativeWindowHandle
                if ($dialogHandle -ne [IntPtr]::Zero) {
                    $dialogElement = [System.Windows.Automation.AutomationElement]::FromHandle($dialogHandle)
                }

                $controlSummary += "Dialog HWND=$dialogHandle"
                foreach ($item in (Get-UiaDescendants $dialogElement)) {
                    $current = $item.Current
                    $controlSummary += '{0} Name="{1}" AutomationId="{2}" ClassName="{3}" PID={4}' -f
                        $current.ControlType.ProgrammaticName, $current.Name, $current.AutomationId, $current.ClassName, $current.ProcessId
                    if ($current.ControlType -eq [System.Windows.Automation.ControlType]::Button -and
                        ($current.Name -eq $okButtonName -or $current.Name -eq "OK") -and
                        $current.ProcessId -eq $accessProcess.Id) {
                        $candidates += @{ Button = $item; Handle = $dialogHandle }
                    }
                }
            }

            $summary = ($controlSummary | Sort-Object) -join '; '
            if ($summary -ne $previousControlSummary) {
                Write-RunLog "Access modal form UIA controls: $summary; foreground=$([AccessUiaDemo.ModalMouseInput]::GetForegroundWindow())."
                if ($candidates.Count -eq 0) {
                    $remaining = 60
                    foreach ($dialogElement in $dialogs.Values) {
                        Write-RawControlTree -Element $dialogElement -Remaining ([ref]$remaining)
                    }
                }
                $previousControlSummary = $summary
            }

            if ($candidates.Count -eq 0 -and $dialogs.Count -gt 0) {
                $aaSummary = @()
                $aaSearchComplete = $true
                foreach ($dialog in $dialogs.Values) {
                    $handle = [IntPtr]$dialog.Current.NativeWindowHandle
                    if ($handle -eq [IntPtr]::Zero) {
                        $aaSearchComplete = $false
                        $aaSummary += 'A matching form has no HWND'
                        continue
                    }
                    try {
                        $buttons = @([AccessUiaDemo.ModalAccessibility]::FindButtons($handle, $okButtonName))
                        $aaSummary += "HWND=$handle matches=$($buttons.Count)"
                        foreach ($button in $buttons) {
                            $candidates += @{ AaButton = $button; Handle = $handle }
                        }
                    }
                    catch [System.Runtime.InteropServices.COMException] {
                        $aaSearchComplete = $false
                        $aaSummary += "HWND=$handle error=$($_.Exception.GetBaseException().Message)"
                    }
                }
                if (-not $aaSearchComplete) {
                    $candidates = @()
                }
                $aaSummary = ($aaSummary | Sort-Object) -join '; '
                if ($aaSummary -ne $previousAaSummary) {
                    Write-RunLog "Active Accessibility scan: $aaSummary."
                    $previousAaSummary = $aaSummary
                }
            }

            if ($candidates.Count -gt 1) {
                throw "Found $($candidates.Count) matching OK buttons across Access modal forms."
            }
            if ($candidates.Count -eq 1) {
                $okButton = $candidates[0].Button
                $aaButton = $candidates[0].AaButton
                $dialogHandle = $candidates[0].Handle
                $method = 'UI Automation'
                if ($aaButton) {
                    $method = 'Active Accessibility'
                    $isClickable = $aaButton.IsClickable
                }
                else {
                    $isClickable = $null -ne (Get-ClickableUiaBounds $okButton)
                }

                if (-not $isClickable) {
                    if (-not $loggedUnsupportedButton) {
                        Write-RunLog "Matched the Access OK button through $method, but it is disabled or has no usable on-screen bounds."
                        $loggedUnsupportedButton = $true
                    }
                }
                else {
                    if ($dialogHandle -eq [IntPtr]::Zero) {
                        throw 'The Access modal form has no native window handle to activate.'
                    }

                    # 前面化の戻り値だけで判断せず、実際の前面ウィンドウを確認する。
                    if ([AccessUiaDemo.ModalMouseInput]::GetForegroundWindow() -ne $dialogHandle) {
                        [void][AccessUiaDemo.ModalMouseInput]::SetForegroundWindow($dialogHandle)
                        Start-Sleep -Milliseconds 150
                    }
                    $front = [AccessUiaDemo.ModalMouseInput]::GetForegroundWindow()
                    if ($front -ne $dialogHandle) {
                        if (-not $waitingForForeground -or $lastForeground -ne $front) {
                            $owner = (Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq $front } | Select-Object -First 1).ProcessName
                            Write-RunLog "OK found; waiting for Access foreground. dialog=$dialogHandle foreground=$front process=$owner. Select the Access dialog to continue."
                            $lastForeground = $front
                        }
                        $waitingForForeground = $true
                        Start-Sleep -Milliseconds 850
                        continue
                    }
                    $waitingForForeground = $false
                    # cboColor のフォーカスを確認してからプルダウンを開く。
                    $form = [System.Windows.Automation.AutomationElement]::FromHandle($dialogHandle)
                    if ($form.Current.Name -cne $dialogTitle -or $form.Current.ProcessId -ne $accessProcess.Id) {
                        throw "Unexpected form before color selection."
                    }
                    # FromHandle で取り直すと Access の子要素が見えない場合がある。
                    $uiaDialog = @($dialogs.Values | Where-Object {
                        [IntPtr]$_.Current.NativeWindowHandle -eq $dialogHandle
                    })
                    if ($uiaDialog.Count -ne 1) { throw "Cannot identify the UIA dialog." }
                    $tabs = 0
                    while (-not (Test-ColorHasFocus -Dialog $uiaDialog[0])) {
                        if ($tabs -ge 10 -or [DateTime]::UtcNow -ge $deadline -or
                            [AccessUiaDemo.ModalMouseInput]::GetForegroundWindow() -ne $dialogHandle) {
                            throw "Could not focus cboColor in the foreground Access form."
                        }
                        [System.Windows.Forms.SendKeys]::SendWait("{TAB}")
                        $tabs++
                        Start-Sleep -Milliseconds 150
                    }
                    Write-RunLog "Verified UIA focus on cboColor after $tabs Tab presses."
                    if ([AccessUiaDemo.ModalMouseInput]::GetForegroundWindow() -ne $dialogHandle) {
                        throw "Access lost focus before opening the color list."
                    }
                    [System.Windows.Forms.SendKeys]::SendWait("{F4}")
                    Start-Sleep -Milliseconds 350
                    if ([AccessUiaDemo.ModalMouseInput]::GetForegroundWindow() -ne $dialogHandle) {
                        throw "Access lost focus while opening the color list."
                    }
                    [System.Windows.Forms.SendKeys]::SendWait("{DOWN 2}{TAB}")
                    do {
                        Start-Sleep -Milliseconds 100
                        $title = $form.Current.Name
                        if ($title -ceq $selectedTitle) { break }
                    } while ([DateTime]::UtcNow -lt $deadline)
                    if ($title -cne $selectedTitle -or $form.Current.IsOffscreen) {
                        throw "Expected visible title [$selectedTitle], got [$title]. No click sent."
                    }
                    $result.selectedColor = $expectedColor
                    Write-RunLog "Verified visible selection: $title"
                    Write-RunLog "Found the Access form OK button through ${method}: $okButtonName"
                    if ($aaButton) {
                        $buttons = @([AccessUiaDemo.ModalAccessibility]::FindButtons($dialogHandle, $okButtonName))
                        if ($buttons.Count -ne 1 -or -not $buttons[0].IsClickable) {
                            throw 'Active Accessibility no longer resolves to one clickable OK button after activating the form.'
                        }
                        $aaButton = $buttons[0]
                        $bounds = @{
                            X = $aaButton.Left
                            Y = $aaButton.Top
                            Width = $aaButton.Width
                            Height = $aaButton.Height
                        }
                    }
                    else {
                        $bounds = Get-ClickableUiaBounds $okButton
                        if ($null -eq $bounds) {
                            throw 'The Access OK button was no longer clickable after activating the form.'
                        }
                    }

                    $clickX = [int][Math]::Round($bounds.X + ($bounds.Width / 2))
                    $clickY = [int][Math]::Round($bounds.Y + ($bounds.Height / 2))
                    if ($aaButton) {
                        $isTargetPoint = [AccessUiaDemo.ModalAccessibility]::IsButtonAtPoint(
                            $dialogHandle, $okButtonName, $aaButton, $clickX, $clickY
                        )
                    }
                    else {
                        $hit = [System.Windows.Automation.AutomationElement]::FromPoint([System.Windows.Point]::new($clickX, $clickY))
                        $walker = [System.Windows.Automation.TreeWalker]::RawViewWalker
                        while ($hit -and $hit.Current.ProcessId -eq $accessProcess.Id -and -not $hit.Equals($okButton)) {
                            $hit = $walker.GetParent($hit)
                        }
                        $isTargetPoint = $hit -and $hit.Equals($okButton)
                    }
                    if (-not $isTargetPoint -or $form.Current.Name -cne $selectedTitle -or
                        [AccessUiaDemo.ModalMouseInput]::GetForegroundWindow() -ne $dialogHandle) {
                        throw 'The click point no longer resolves to the Access OK button in the foreground form.'
                    }
                    [AccessUiaDemo.ModalMouseInput]::Click($clickX, $clickY)
                    $result.okClicked = $true
                    $result.clickMethod = $method
                    Write-RunLog "Sent a mouse click to the center of the $method button bounds: x=$clickX, y=$clickY."
                }
            }
        }
        catch [System.Windows.Automation.ElementNotAvailableException] {
            Write-RunLog 'A UIA element disappeared during the scan; retrying.'
        }

        if ($result.okClicked) {
            break
        }

        # 待ち時間中の状態を10秒ごとに記録し、どこで検出に失敗したか追えるようにします。
        if (([DateTime]::UtcNow - $lastScanLogTime).TotalSeconds -ge 10) {
            Write-RunLog "Button scan: processId=$($accessProcess.Id), windows=$matchingWindowCount, dialogs=$($dialogs.Count), OK buttons=$($candidates.Count)."
            $lastScanLogTime = [DateTime]::UtcNow
        }

        # Accessの起動・フォーム表示に時間がかかる場合に備え、短い間隔で再探索します。
        Start-Sleep -Milliseconds 500
    }

    if (-not $result.okClicked) {
        Write-RunLog "Last completed UIA control snapshot: $previousControlSummary"
        if ($waitingForForeground) {
            throw "OK found but Access did not reach foreground within $DialogTimeoutSeconds seconds. No click sent."
        }
        # 期限までにボタンを押せなかった事実を結果に残します。
        throw "Timed out after $DialogTimeoutSeconds seconds waiting for '$dialogClassName' / '$okButtonName' through UI Automation or Active Accessibility."
    }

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
