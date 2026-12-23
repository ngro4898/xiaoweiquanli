# ============================================================
#  基层小微权力「监督一点通」—— 逐类逐条浏览 + 定时重新进入 + 定时转发
#  （发布版 1.2 · 2026-12-23）配置好后双击同目录的「启动_浏览版.bat」即可
#  前提：小程序已经打开（本脚本不负责用微信搜索打开）
#  每一轮：关掉「惠民资金发放情况」弹窗 → 点「否」→ 往下拉
#          → 点分类 → 点第 N 条 → 看详情
#          → 点「···」→「重新进入小程序」（回到刷新后的首页）
#          → 每成功 N 次转发两条：①详情页那条 ②回到首页后再转主页面那条
#  一类里的每一条都点完，自动换下一个分类，全部走完再从头循环
#  停止：按 ESC 键（随时可停），或在目录里新建 stop.txt
#  用法：双击同目录的「启动_浏览版.bat」
#
#  第一次用请先看同目录的「使用说明.txt」，并把下面配置区填一下。
#
#  关于「适配不同电脑」：
#   1) 所有控件（关闭 / 否 / 分类 / 条目标题 / 菜单里的「转发给朋友」
#      「重新进入小程序」/「···」胶囊）都是按控件名字在 UI 自动化树里找的，
#      不靠记坐标，所以窗口多大、1600×900 还是 2K、100% 还是 150% 缩放都不影响。
#   2) 窗口每轮都会按当前显示器的工作区重新摆一次（放不下就等比缩小）。
#   3) 只有极少数兜底点击用「DPI 缩放 × 逻辑像素」，同样与窗口大小无关。
# ============================================================

# ---------------- 配置区（一般只需要改这里） ----------------
# 要浏览的分类（按页面上的顺序，名字必须一模一样，含中文引号、括号）
# 不想浏览某一类，就把那一行删掉或前面加 # 注释掉。
$分类列表 = @(
    '党务村（社区）务工作类'
    '集体“三资”管理类'
    '工程建设项目类'
    '财政拨付资金类'
    '村级集体经济组织运营管理类'
    # '其他重要工作'          ← 这个分类点了不跳转，默认不看；想加回来把行首的 # 删掉
    # '新闻公告'              ← 默认不看；想加回来把行首的 # 删掉
)
$每类最多条    = 30                      # 每个分类最多浏览多少条（防止某一类数不清时死循环）
$总轮数        = 0                       # 一共跑多少轮；0 = 一直循环
$间隔秒        = 2                       # 每轮之间等待多少秒
$进入后等待秒  = 2                       # 点完「重新进入小程序」后等页面加载的秒数

# 转发到哪个群：填群聊名字，必须和微信里显示的一模一样。
# 留空 '' 就不转发，只浏览。
$转发群名      = '小微权力转发小群'
$每N轮转发     = 6                       # 每成功浏览 N 次转发 2 条（详情页 1 条 + 回首页后主页面 1 条）；0 = 不转发

# 有的电脑每进一次小程序都要先选所在地区。
# 按「省 → 市 → 县 → 镇 → 村」的顺序填在里面，脚本会自己一层层点下去；
# 名字必须和页面上显示的一模一样。你的电脑不弹这个页面，就让它空着。
# 例如：
#   $地区路径 = @('某某省','某某市','某某县','某某镇','某某村')
$地区路径 = @(
)
# -----------------------------------------------------------

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$logFile  = Join-Path $scriptDir '运行日志_浏览版.txt'
$stopFile = Join-Path $scriptDir 'stop.txt'

function Write-Log([string]$msg) {
    $line = '[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $msg
    Write-Host $line
    try { Add-Content -LiteralPath $logFile -Value $line -Encoding UTF8 } catch {}
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Collections.Generic;
public class WxMini2 {
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern IntPtr SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr p);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
  [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint a, uint b, bool f);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(POINT p);
  [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int vKey);
  [DllImport("user32.dll")] public static extern uint GetDpiForWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern uint SendInput(uint n, INPUT[] inputs, int cb);
  public delegate bool EnumProc(IntPtr h, IntPtr p);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; public POINT(int x, int y){ X=x; Y=y; } }
  [StructLayout(LayoutKind.Sequential)] public struct KEYBDINPUT { public ushort wVk; public ushort wScan; public uint dwFlags; public uint time; public IntPtr dwExtraInfo; }
  [StructLayout(LayoutKind.Explicit, Size = 40)] public struct INPUT { [FieldOffset(0)] public uint type; [FieldOffset(8)] public KEYBDINPUT ki; }

  // 直接按「字符」打进去（中文也行），完全不依赖剪贴板，剪贴板被占用也不会出错
  public static void TypeText(string s) {
    if (s == null || s.Length == 0) return;
    var arr = new INPUT[s.Length * 2];
    for (int i = 0; i < s.Length; i++) {
      arr[i * 2]     = new INPUT { type = 1, ki = new KEYBDINPUT { wVk = 0, wScan = s[i], dwFlags = 0x0004 } };
      arr[i * 2 + 1] = new INPUT { type = 1, ki = new KEYBDINPUT { wVk = 0, wScan = s[i], dwFlags = 0x0004 | 0x0002 } };
    }
    SendInput((uint)arr.Length, arr, Marshal.SizeOf(typeof(INPUT)));
  }

  public static List<string> Dump() {
    var res = new List<string>();
    EnumWindows((h, p) => {
      var sb = new StringBuilder(512); GetWindowText(h, sb, 512);
      var t = sb.ToString(); if (t.Length == 0) return true;
      uint pid; GetWindowThreadProcessId(h, out pid);
      RECT r; GetWindowRect(h, out r);
      res.Add(h.ToInt64() + "|" + pid + "|" + t + "|" + r.Left + "," + r.Top + "," + r.Right + "," + r.Bottom + "|" + IsWindowVisible(h));
      return true;
    }, IntPtr.Zero);
    return res;
  }

  public static int PidAtPoint(int x, int y) {
    IntPtr h = WindowFromPoint(new POINT(x, y));
    if (h == IntPtr.Zero) return 0;
    uint pid; GetWindowThreadProcessId(h, out pid);
    return (int)pid;
  }

  public static void Topmost(IntPtr h, bool on) {
    SetWindowPos(h, on ? new IntPtr(-1) : new IntPtr(-2), 0, 0, 0, 0, 0x0001 | 0x0002);
  }

  public static void ForceForeground(IntPtr h) {
    ShowWindow(h, 9);
    Topmost(h, true);
    uint dummy = 0;
    uint fg = GetWindowThreadProcessId(GetForegroundWindow(), out dummy);
    uint me = GetCurrentThreadId();
    AttachThreadInput(me, fg, true);
    BringWindowToTop(h);
    SetForegroundWindow(h);
    AttachThreadInput(me, fg, false);
  }

  // 点一下：移过去等 90ms，按下到抬起 35ms（快，但不会漏点击）
  public static void Click(int x, int y) {
    SetCursorPos(x, y);
    System.Threading.Thread.Sleep(90);
    mouse_event(0x0002, 0, 0, 0, IntPtr.Zero);
    System.Threading.Thread.Sleep(35);
    mouse_event(0x0004, 0, 0, 0, IntPtr.Zero);
  }

  // 滚一下：0x0800 = 滚轮，delta 正数向上、负数向下
  public static void Wheel(int x, int y, int delta) {
    SetCursorPos(x, y);
    System.Threading.Thread.Sleep(50);
    mouse_event(0x0800, 0, 0, (uint)delta, IntPtr.Zero);
  }
}
"@
[void][WxMini2]::SetProcessDPIAware()

# ---------------- 窗口基础工具 ----------------
function Get-WindowsByTitle([string]$pattern) {
    $res = @()
    foreach ($line in [WxMini2]::Dump()) {
        $p = $line -split '\|'
        if ($p[2] -like $pattern) {
            $res += [pscustomobject]@{ Hwnd = [IntPtr][int64]$p[0]; ProcessId = [int]$p[1]; Title = $p[2]; Visible = $p[4] }
        }
    }
    return $res
}

# 小程序窗口：进程 WeChatAppEx，标题里带「小微」
function Get-MiniWindow {
    foreach ($w in (Get-WindowsByTitle '*小微*')) {
        $proc = Get-Process -Id $w.ProcessId -ErrorAction SilentlyContinue
        if ($proc -and $proc.ProcessName -eq 'WeChatAppEx') { return $w }
    }
    foreach ($w in (Get-WindowsByTitle '*小微*')) { return $w }
    return $null
}

# 转发弹窗：标题里带「发送给」
function Get-ShareDialog {
    foreach ($w in (Get-WindowsByTitle '*发送给*')) { return $w }
    return $null
}

# 往剪贴板写文字：剪贴板偶尔被别的程序占着，会报
# 「Set-Clipboard : Requested Clipboard operation did not succeed」，
# 这里换几种办法多试几次，全失败就返回 $false（不会让脚本崩掉）。
function Set-ClipText([string]$text) {
    for ($i = 1; $i -le 8; $i++) {
        try { Set-Clipboard -Value $text -ErrorAction Stop; return $true } catch {}
        try { [System.Windows.Forms.Clipboard]::SetText($text); return $true } catch {}
        try {
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = "$env:SystemRoot\System32\clip.exe"
            $psi.RedirectStandardInput = $true
            $psi.UseShellExecute = $false
            $p = [System.Diagnostics.Process]::Start($psi)
            $p.StandardInput.Write($text)
            $p.StandardInput.Close()
            if ($p.WaitForExit(2000) -and $p.ExitCode -eq 0) { return $true }
        } catch {}
        Start-Sleep -Milliseconds 300
    }
    return $false
}

function Get-RectOf([IntPtr]$h) {
    $r = New-Object WxMini2+RECT
    [void][WxMini2]::GetWindowRect($h, [ref]$r)
    return [pscustomobject]@{ Left = $r.Left; Top = $r.Top; Right = $r.Right; Bottom = $r.Bottom; Width = ($r.Right - $r.Left); Height = ($r.Bottom - $r.Top) }
}

function Capture-Window($r) {
    if ($r.Width -le 0 -or $r.Height -le 0) { return $null }
    $bmp = New-Object System.Drawing.Bitmap $r.Width, $r.Height
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($r.Left, $r.Top, 0, 0, (New-Object System.Drawing.Size $r.Width, $r.Height))
    $g.Dispose()
    return $bmp
}

function Get-PatchLuma($bmp, [int]$x, [int]$y) {
    $sum = 0.0; $n = 0
    for ($i = -4; $i -le 4; $i += 4) {
        for ($j = -4; $j -le 4; $j += 4) {
            $px = $x + $i; $py = $y + $j
            if ($px -ge 0 -and $py -ge 0 -and $px -lt $bmp.Width -and $py -lt $bmp.Height) {
                $c = $bmp.GetPixel($px, $py)
                $sum += ($c.R * 0.299 + $c.G * 0.587 + $c.B * 0.114)
                $n++
            }
        }
    }
    if ($n -eq 0) { return 0.0 }
    return $sum / $n
}

# 「···」菜单是否展开（兜底判据）：菜单是白色大卡片，正常情况下这块是深红横幅
function Test-MenuOpen($bmp, [double]$s) {
    $pts = @(@(93, 80), @(147, 133), @(200, 107))
    foreach ($p in $pts) {
        $x = [int]($p[0] * $s)
        $y = [int]($p[1] * $s)
        if ($x -ge $bmp.Width -or $y -ge $bmp.Height) { continue }
        if ((Get-PatchLuma $bmp $x $y) -lt 190) { return $false }
    }
    return $true
}

function Close-Bitmap($bmp) { if ($bmp) { try { $bmp.Dispose() } catch {} } }

# ---------------- 停止控制：ESC 键 / stop.txt ----------------
$script:escGuard   = $false
$script:stopReason = ''

function Test-EscDown {
    $v = [WxMini2]::GetAsyncKeyState(0x1B)     # 0x1B = ESC
    return (($v -band 0x8000) -ne 0 -or ($v -band 0x0001) -ne 0)
}

function Wait-Breakable([double]$seconds) {
    $left = [int]($seconds * 1000)
    while ($left -gt 0) {
        if (Test-Path -LiteralPath $stopFile) { $script:stopReason = 'stop.txt'; return $true }
        if (-not $script:escGuard -and (Test-EscDown)) { $script:stopReason = 'ESC'; return $true }
        Start-Sleep -Milliseconds 100
        $left -= 100
    }
    return $false
}

# 短睡一会儿，但每 120 毫秒瞄一眼 ESC / stop.txt，按了立刻就停（不用等这一步走完）
function Sleep-B([int]$ms) {
    $left = $ms
    while ($left -gt 0) {
        if ($script:stopReason) { return $true }
        if (Test-Path -LiteralPath $stopFile) { $script:stopReason = 'stop.txt'; return $true }
        if (-not $script:escGuard -and (Test-EscDown)) { $script:stopReason = 'ESC'; return $true }
        $step = [Math]::Min(120, $left)
        Start-Sleep -Milliseconds $step
        $left -= $step
    }
    return [bool]$script:stopReason
}

# 已经按过 ESC / 出现过 stop.txt 了？各步骤里随手查一下，好尽快收工
function Stop-Now { return [bool]$script:stopReason }

# 脚本自己按 ESC 时临时屏蔽监听，免得把自己停了
function Send-EscKey {
    $script:escGuard = $true
    [System.Windows.Forms.SendKeys]::SendWait('{ESC}')
    Start-Sleep -Milliseconds 300
    [void][WxMini2]::GetAsyncKeyState(0x1B)
    Start-Sleep -Milliseconds 100
    [void][WxMini2]::GetAsyncKeyState(0x1B)
    $script:escGuard = $false
}

# 当前窗口所在显示器的缩放比例（100% = 1，125% = 1.25，150% = 1.5…）
function Get-ScaleOf([IntPtr]$h) {
    $dpi = 96
    try { $d = [WxMini2]::GetDpiForWindow($h); if ($d -gt 0) { $dpi = [int]$d } } catch {}
    $s = $dpi / 96.0
    # 偶尔取到离谱的 DPI（窗口被最大化/跨屏时会这样），退回 1 倍，免得窗口被拉成整屏
    if ($s -lt 0.5 -or $s -gt 3) { $s = 1.0 }
    return $s
}

# 把小程序窗口摆成「手机比例 + 置顶」，塞进当前显示器的工作区（扣任务栏，支持多显示器）
function Set-WindowStandard([IntPtr]$h) {
    $r  = Get-RectOf $h
    $s  = Get-ScaleOf $h
    $wa = $null
    try { $wa = [System.Windows.Forms.Screen]::FromHandle($h).WorkingArea } catch {}
    if (-not $wa) { $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea }

    $w  = [int](428 * $s)
    $hh = [int](787 * $s)
    $maxW = $wa.Width - 40
    $maxH = $wa.Height - 40
    if ($hh -gt $maxH -or $w -gt $maxW) {
        # 屏幕装不下就整体等比缩小（比例不变）
        $k = $maxH / (787.0 * $s)
        $k2 = $maxW / (428.0 * $s)
        if ($k2 -lt $k) { $k = $k2 }
        $w  = [int](428 * $s * $k)
        $hh = [int](787 * $s * $k)
    }
    if ($w -lt [int](250 * $s)) { $w = [int](250 * $s) }
    if ($hh -lt [int](520 * $s)) { $hh = [int](520 * $s) }
    if ($w -gt $wa.Width - 20) { $w = $wa.Width - 20 }
    if ($hh -gt $wa.Height - 20) { $hh = $wa.Height - 20 }

    $x = $wa.Right - $w - 30
    $y = $wa.Top + 20
    if ($x -lt $wa.Left) { $x = $wa.Left + 10 }

    if ($r.Width -eq $w -and $r.Height -eq $hh -and $r.Left -eq $x -and $r.Top -eq $y) {
        [WxMini2]::Topmost($h, $true)
        return
    }
    [void][WxMini2]::SetWindowPos($h, [IntPtr]::Zero, $x, $y, $w, $hh, 0x0004 -bor 0x0010)
    Start-Sleep -Milliseconds 450
    [WxMini2]::Topmost($h, $true)
}

function Assert-Foreground([IntPtr]$h) {
    for ($i = 0; $i -lt 3; $i++) {
        [WxMini2]::ForceForeground($h)
        Start-Sleep -Milliseconds 200
        if ([WxMini2]::GetForegroundWindow() -eq $h) { return $true }
    }
    return $false
}

# ---------------- 小程序界面：靠 UI 自动化按名字找控件 ----------------
# 注意：不能用 AutomationElement.FromHandle(小程序窗口)，那个在这类窗口上会抛错，
#       必须从 RootElement 的子级里按标题找。
function Get-UiaWindow {
    try {
        $root = [System.Windows.Automation.AutomationElement]::RootElement
        $kids = $root.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
        foreach ($e in $kids) {
            try {
                if ($e.Current.Name -like '*小微*' -and $e.Current.ClassName -eq 'Chrome_WidgetWin_0') { return $e }
            } catch {}
        }
    } catch {}
    return $null
}

function Get-AllNodes($win) {
    $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::IsControlElementProperty, $true)
    return $win.FindAll([System.Windows.Automation.TreeScope]::Descendants, $cond)
}

# 一次读完整个界面，返回「名字 + 类型 + 元素」的清单。
# 轮询等页面时用它，比反复按名字找快很多（页面白屏/加载中不会白等好几秒）。
function Get-NodeList {
    $win = Get-UiaWindow
    if (-not $win) { return $null }
    $list = New-Object System.Collections.ArrayList
    foreach ($e in (Get-AllNodes $win)) {
        try {
            [void]$list.Add([pscustomobject]@{
                Name = $e.Current.Name
                Type = $e.Current.ControlType.ProgrammaticName
                El   = $e
            })
        } catch {}
    }
    return $list
}

# 在清单里按名字（可选类型）取第一个元素
function Node-In($list, [string]$name, [string]$type = '') {
    if (-not $list) { return $null }
    foreach ($x in $list) {
        if ($x.Name -ne $name) { continue }
        if ($type -ne '' -and $x.Type -ne "ControlType.$type") { continue }
        return $x.El
    }
    return $null
}

function Find-Node([string]$name, [string]$type) {
    $win = Get-UiaWindow
    if (-not $win) { return $null }
    foreach ($e in (Get-AllNodes $win)) {
        try {
            if ($e.Current.Name -eq $name) {
                if ($type -eq '' -or $e.Current.ControlType.ProgrammaticName -eq "ControlType.$type") { return $e }
            }
        } catch {}
    }
    return $null
}

function Click-Node($e) {
    $b = $e.Current.BoundingRectangle
    if ($b.Width -le 0 -or $b.Height -le 0) { return $false }
    $cx = [int]($b.X + $b.Width / 2)
    $cy = [int]($b.Y + $b.Height / 2)
    [WxMini2]::Click($cx, $cy)
    return $true
}

function Wait-Node([string]$name, [string]$type, [int]$seconds) {
    for ($i = 0; $i -lt ($seconds * 4); $i++) {
        $e = Find-Node $name $type
        if ($e) { return $e }
        Start-Sleep -Milliseconds 250
        if (-not $script:escGuard -and (Test-EscDown)) { $script:stopReason = 'ESC'; return $null }
    }
    return $null
}

# 把某个元素滚到页面中间区域，再返回它
# 滚页面：有些电脑/微信版本的 webview 里「鼠标滚轮」完全没反应（实测截图一动不动），
# 用 UI 自动化的「滚动模式」才真的能滚。两个都发一遍，哪个生效算哪个。
function Scroll-PageCtrl([int]$dir, [bool]$big = $false) {
    $win = Get-UiaWindow
    $mw  = Get-MiniWindow
    if (-not $win -or -not $mw) { return $false }
    $r = Get-RectOf $mw.Hwnd
    $amt = [System.Windows.Automation.ScrollAmount]::SmallIncrement
    if ($big) { $amt = [System.Windows.Automation.ScrollAmount]::LargeIncrement }
    if ($dir -lt 0) {
        if ($big) { $amt = [System.Windows.Automation.ScrollAmount]::LargeDecrement }
        else      { $amt = [System.Windows.Automation.ScrollAmount]::SmallDecrement }
    }
    $done = 0
    foreach ($e in (Get-AllNodes $win)) {
        try {
            $p = $null
            if (-not $e.TryGetCurrentPattern([System.Windows.Automation.ScrollPattern]::Pattern, [ref]$p)) { continue }
            $sp = [System.Windows.Automation.ScrollPattern]$p
            if (-not $sp.Current.VerticallyScrollable) { continue }
            $b = $e.Current.BoundingRectangle
            if ($b.Width -le 1 -or $b.Height -le 1) { continue }
            if ($b.Bottom -lt $r.Top -or $b.Top -gt $r.Bottom) { continue }
            $sp.Scroll([System.Windows.Automation.ScrollAmount]::NoAmount, $amt)
            $done++
        } catch {}
    }
    return ($done -gt 0)
}
function Scroll-NodeIntoView([string]$name, [string]$type, [int]$maxTry) {
    for ($k = 0; $k -lt $maxTry; $k++) {
        $e = Find-Node $name $type
        if (-not $e) {
            # 页面还在加载时控件可能还没出来，先等一会儿再找，别一眼没看到就放弃
            if ($k -lt 8) { Start-Sleep -Milliseconds 300; continue }
            return $null
        }
        $win = Get-MiniWindow
        if (-not $win) { return $null }
        $r = Get-RectOf $win.Hwnd
        $s = Get-ScaleOf $win.Hwnd
        $b = $e.Current.BoundingRectangle
        $cy = [int]($b.Y + $b.Height / 2)
        $topLimit = $r.Top + [int](140 * $s)
        $botLimit = $r.Top + $r.Height - [int](130 * $s)
        if ($cy -ge $topLimit -and $cy -le $botLimit) { return $e }
        # 离得远就滚一大步（约一屏），离得近就一小步（约 40 像素），不容易滚过头
        $mid  = [int](($topLimit + $botLimit) / 2)
        $need = $cy - $mid
        $big  = ([math]::Abs($need) -gt 400)
        [void](Scroll-PageCtrl ([math]::Sign($need)) $big)
        [WxMini2]::Wheel(($r.Left + [int]($r.Width / 2)), ($r.Top + [int]($r.Height * 0.55)), (-[int](180 * $s)))
        Start-Sleep -Milliseconds 250
    }
    return $null
}

# 列表里的「条目标题」：宽文本、名字够长、不是说明性文案
function Get-ItemTitles {
    $win = Get-UiaWindow
    if (-not $win) { return @() }
    $mw = Get-MiniWindow
    $topLimit = -100000
    $winW = 600
    if ($mw) {
        $mr = Get-RectOf $mw.Hwnd
        $topLimit = $mr.Top + 60
        $winW = $mr.Width
    }
    # 条目标题一定占窗口宽度的大半，用比例判断，窗口被缩小也不会一条都认不出来
    $minW = [int]($winW * 0.55)
    $res = @()
    foreach ($e in (Get-AllNodes $win)) {
        try {
            if ($e.Current.ControlType.ProgrammaticName -ne 'ControlType.Text') { continue }
            $n = $e.Current.Name
            if (-not $n) { continue }
            if ($n.Length -lt 10) { continue }
            if ($n -like '*投诉*') { continue }
            if ($n -like '*松开使用*') { continue }
            if ($n -like '*基层小微权力监督*') { continue }
            if ($n -like '*公示信息*') { continue }
            $b = $e.Current.BoundingRectangle
            if ($b.Width -lt $minW) { continue }
            if (($b.Y + $b.Height) -lt $topLimit) { continue }
            $res += [pscustomobject]@{ Name = $n; Y = [int]$b.Y; X = [int]$b.X; W = [int]$b.Width; H = [int]$b.Height }
        } catch {}
    }
    $res = $res | Sort-Object Y
    return $res
}

# 关掉首页的「惠民资金发放情况」弹窗：先点「否」，再点「关闭」
function Close-Popups {
    $done = $false
    for ($k = 0; $k -lt 6; $k++) {
        $no = Find-Node '否' 'Button'
        if ($no) {
            [void](Click-Node $no)
            Write-Log '  → 订阅提醒：已点「否」'
            Start-Sleep -Milliseconds 700
            continue
        }
        $cl = Find-Node '关闭' 'Button'
        if ($cl) {
            [void](Click-Node $cl)
            Write-Log '  → 已点「关闭」'
            Start-Sleep -Milliseconds 600
            continue
        }
        $done = $true
        break
    }
    return $done
}

# 等首页真正准备好：弹窗（惠民资金发放情况 / 消息订阅）都关掉、分类宫格也出来了。
# 「重新进入小程序」之后大概要 3~5 秒页面才稳定，太早去点分类是点不动的。
# 有些电脑每次进小程序都先弹「选择所在地区」，这里会顺手把地区点好。
function Test-RegionPage {
    if (Find-Node '常用服务' 'Text') { return $false }
    if (Find-Node '全国' 'Text') { return $true }
    return $false
}

# 按名字找节点；不在能点的范围内就先滚一滚再点。点成功返回 $true。
function Click-NameScroll([string]$name, [int]$maxTry = 12) {
    for ($k = 0; $k -lt $maxTry; $k++) {
        $e = Find-Node $name 'Text'
        if (-not $e) { return $false }
        $win = Get-MiniWindow
        if (-not $win) { return $false }
        $r = Get-RectOf $win.Hwnd
        $s = Get-ScaleOf $win.Hwnd
        $b = $e.Current.BoundingRectangle
        $cy = [int]($b.Y + $b.Height / 2)
        $topLimit = $r.Top + [int](120 * $s)
        $botLimit = $r.Top + $r.Height - [int](90 * $s)
        if ($cy -ge $topLimit -and $cy -le $botLimit) {
            [void](Click-Node $e)
            return $true
        }
        $mid3  = [int](($topLimit + $botLimit) / 2)
        $need3 = $cy - $mid3
        $big3  = ([math]::Abs($need3) -gt 400)
        [void](Scroll-PageCtrl ([math]::Sign($need3)) $big3)
        [WxMini2]::Wheel(($r.Left + [int]($r.Width / 2)), ($r.Top + [int]($r.Height * 0.6)), (-[int](200 * $s)))
        Start-Sleep -Milliseconds 450
    }
    return $false
}

# 在「选择所在地区」页时，按 $地区路径 一层层点下去，直到看到村首页
function Test-OnHome {
    if (Find-Node '常用服务' 'Text') { return $true }
    foreach ($c in $分类列表) { if (Find-Node $c 'Text') { return $true } }
    return $false
}

function Ensure-Region {
    if (-not (Test-RegionPage)) { return $true }
    Write-Log '  → 出现选择地区页面，自动点选所在地区'
    foreach ($nm in $地区路径) {
        if (Test-OnHome) { break }
        for ($t = 0; $t -lt 3; $t++) {
            if (Test-OnHome) { break }
            # 先把「关闭 / 否」这类弹窗点掉，不然会挡住地区列表
            [void](Close-Popups)
            if (-not (Find-Node $nm 'Text')) { Start-Sleep -Milliseconds 500; continue }
            if (Click-NameScroll $nm) { Write-Log ("    → 已点「" + $nm + "」"); Start-Sleep -Milliseconds 900; break }
            Start-Sleep -Milliseconds 400
        }
    }
    if (Test-OnHome) { Write-Log '    → 已经进到村首页'; return $true }
    Write-Log '    ⚠ 地区好像没选完，继续往下试'
    return $false
}

function Wait-HomeReady([int]$maxMs = 45000) {
    $t0 = Get-Date
    $stable = 0
    while (((Get-Date) - $t0).TotalMilliseconds -lt $maxMs) {
        if (Stop-Now) { return $false }
        if (-not $script:escGuard -and (Test-EscDown)) { $script:stopReason = 'ESC'; return $false }
        # 一次把整棵树读下来，后面全是本地判断，转得快
        $L = Get-NodeList
        if (-not $L) { Start-Sleep -Milliseconds 500; continue }

        # ① 弹窗先关（挡住宫格和地区列表）
        $no = Node-In $L '否'
        if ($no) { [void](Click-Node $no); Write-Log '  → 订阅提醒：已点「否」'; Start-Sleep -Milliseconds 500; $stable = 0; continue }
        $cl = Node-In $L '关闭'
        if ($cl) { [void](Click-Node $cl); Write-Log '  → 已点「关闭」'; Start-Sleep -Milliseconds 500; $stable = 0; continue }

        # ② 是不是首页
        $onHome = (Node-In $L '常用服务') -ne $null
        if (-not $onHome) {
            foreach ($c in $分类列表) { if (Node-In $L $c) { $onHome = $true; break } }
        }

        # ③ 还没到首页：是地区页就点地区，是空白/加载中就继续等
        if (-not $onHome) {
            if ((Node-In $L '全国') -ne $null) { [void](Ensure-Region); continue }
            $stable = 0
            Start-Sleep -Milliseconds 500
            continue
        }

        if ((Node-In $L '信息详情') -ne $null) { $stable = 0 } else { $stable++ }
        if ($stable -ge 2) { return $true }
        Start-Sleep -Milliseconds 400
    }
    return $false
}


# 关键：右上角那个「···」胶囊、以及它弹出的菜单，都能在 UI 自动化树里找到。
# 所以不靠窗口宽高百分比猜坐标：
#   ① 顶部右上角三个并排小方块，最左边那个就是「···」；
#   ② 菜单弹出后直接按名字找「转发给朋友」「重新进入」，点它的中心。
function Get-CapsuleDots($win) {
    $r = Get-RectOf $win.Hwnd
    $s = Get-ScaleOf $win.Hwnd
    $ue = Get-UiaWindow
    if (-not $ue) { return $null }
    $best = $null
    foreach ($e in (Get-AllNodes $ue)) {
        try {
            if ($e.Current.ControlType.ProgrammaticName -ne 'ControlType.Group') { continue }
            $b = $e.Current.BoundingRectangle
            if ($b.Width -lt (24 * $s) -or $b.Width -gt (80 * $s)) { continue }
            if ($b.Height -lt (18 * $s) -or $b.Height -gt (70 * $s)) { continue }
            if ($b.Y -lt ($r.Top + 8 * $s) -or $b.Y -gt ($r.Top + 95 * $s)) { continue }
            # 三个点那个胶囊固定贴在窗口右边缘往里一点点，按「离右边多远」认，窗口大小变了也不会认错
            $cx = $b.X + $b.Width / 2
            $gap = $r.Right - $cx
            if ($gap -lt (60 * $s) -or $gap -gt (200 * $s)) { continue }
            if (-not $best -or $cx -lt $best.X) {
                $best = [pscustomobject]@{ X = [int]$cx; Y = [int]($b.Y + $b.Height / 2) }
            }
        } catch {}
    }
    return $best
}

# 菜单项的文字节点（菜单没弹出来就返回 null）
function Find-MenuNode([string[]]$names) {
    $win = Get-UiaWindow
    if (-not $win) { return $null }
    foreach ($e in (Get-AllNodes $win)) {
        try {
            if ($e.Current.ControlType.ProgrammaticName -ne 'ControlType.Text') { continue }
            $n = $e.Current.Name
            if (-not $n) { continue }
            if ($names -contains $n) {
                $b = $e.Current.BoundingRectangle
                if ($b.Width -gt 0 -and $b.Height -gt 0) { return $e }
            }
        } catch {}
    }
    return $null
}

function Test-MenuOpenUia {
    return [bool](Find-MenuNode @('重新进入', '重新进入小程序', '转发给朋友'))
}

function Open-DotsMenu($win) {
    $r = Get-RectOf $win.Hwnd
    $s = Get-ScaleOf $win.Hwnd
    if (Test-MenuOpenUia) { return $true }
    for ($i = 1; $i -le 4; $i++) {
        [void](Assert-Foreground $win.Hwnd)
        $dots = Get-CapsuleDots $win
        if ($dots) {
            Write-Log ("    · 点右上角三个点 @" + $dots.X + "," + $dots.Y + "（第 " + $i + " 次）")
            [WxMini2]::Click($dots.X, $dots.Y)
        } else {
            Write-Log '    · 没认出三个点，按窗口右上角估个位置点'
            [WxMini2]::Click(($r.Right - [int](113 * $s)), ($r.Top + [int](40 * $s)))
        }
        # 菜单有展开动画：先给 600 毫秒让它出来，再每 200 毫秒看一次
        Start-Sleep -Milliseconds 600
        if (Test-MenuOpenUia) { Write-Log '    · 菜单弹出来了'; return $true }
        for ($w = 0; $w -lt 5; $w++) {
            Start-Sleep -Milliseconds 200
            if (Test-MenuOpenUia) { Write-Log '    · 菜单弹出来了'; return $true }
        }
    }
    return $false
}

# ---------------- 一轮「浏览公示」 ----------------
# 返回：'ok' = 打开了第 index 条详情页；'end' = 这一类没有第 index 条（看完了）；'fail' = 出问题
function Invoke-Browse([string]$catName, [int]$index) {
    $win = Get-MiniWindow
    if (-not $win) { Write-Log '⚠ 小程序窗口不在'; return 'fail' }
    if (Stop-Now) { return 'fail' }
    Set-WindowStandard $win.Hwnd
    $win = Get-MiniWindow
    [void](Assert-Foreground $win.Hwnd)
    if (Sleep-B 200) { return 'fail' }

    # 1. 等首页准备好（弹窗关掉、分类宫格出来）
    if (-not (Wait-HomeReady 45000)) { Write-Log '⚠ 首页还没完全准备好，先试着往下走' }
    if (Stop-Now) { return 'fail' }

    # 2. 滚到分类并点开；3. 等列表出来
    #    （页面可能还在加载，第一次没进列表就「重新进入」再试一次，避免整轮报废）
    $titles = @()
    for ($attempt = 1; $attempt -le 2; $attempt++) {
        # 首页那张「惠民资金发放情况」小卡片会浮在分类上面，点之前再确认一次没被挡
        [void](Close-Popups)
        $jumped = $false
        for ($ct = 1; $ct -le 3; $ct++) {
            $cat = Scroll-NodeIntoView $catName 'Text' 20
            if (-not $cat) { Write-Log ("❌ 界面上没找到分类「$catName」"); return 'fail' }
            [void](Click-Node $cat)
            if ($ct -gt 1) { Write-Log ("  → 已点分类「$catName」（第 $ct 次）") } else { Write-Log ("  → 已点分类「$catName」") }
            # 点完先看两三秒有没有跳转，没跳转就重新取坐标再点，别直接浪费一整轮
            for ($w = 0; $w -lt 6; $w++) {
                if (Sleep-B 300) { return 'fail' }
                if ((@(Get-ItemTitles | Where-Object { $_.Name -ne $catName -and ($分类列表 -notcontains $_.Name) })).Count -ge 1) { $jumped = $true; break }
            }
            if ($jumped) { break }
            Write-Log '    → 好像没打开列表，重新定位再点一次'
        }
        if (-not $jumped) { Write-Log '  ⚠ 点了三次都没进列表' }

        # 刚进列表页时页面上只有那行分类标题（名字长又宽，会被误当成条目，先排掉）；
        # 连续两次数出来的条数一样，才算真的加载好了。首屏没条目时往下滚一下探探路。
        Start-Sleep -Milliseconds 500
        $titles = @()
        $prevCount = -1
        $rrNow = Get-RectOf $win.Hwnd
        $sNow = Get-ScaleOf $win.Hwnd
        for ($i = 0; $i -lt 20; $i++) {
            Start-Sleep -Milliseconds 300
            $titles = @(Get-ItemTitles | Where-Object { $_.Name -ne $catName -and ($分类列表 -notcontains $_.Name) })
            if ($titles.Count -ge 1 -and $titles.Count -eq $prevCount) { break }
            $prevCount = $titles.Count
            if ($i -ge 4 -and ($i % 3) -eq 0) {
                # 等了几次还没条目，可能列表在下面没渲染出来，小步往下滚试试
        [void](Scroll-PageCtrl (-1) $true)
                [WxMini2]::Wheel(($rrNow.Left + [int]($rrNow.Width / 2)), ($rrNow.Top + [int]($rrNow.Height * 0.55)), (-[int](180 * $sNow)))
                Start-Sleep -Milliseconds 200
            }
        }
        $titles = @(Get-ItemTitles | Where-Object { $_.Name -ne $catName -and ($分类列表 -notcontains $_.Name) })
        if ($titles.Count -ge 1) { break }
        if ($attempt -eq 1) {
            Write-Log '  ⚠ 列表没出来，重新进入小程序再来一次'
            if (-not (Invoke-Reenter)) { [void](Sleep-B 2000) }
            $win = Get-MiniWindow
            if (-not $win) { return 'fail' }
            Set-WindowStandard $win.Hwnd
            if (-not (Wait-HomeReady 45000)) { [void](Sleep-B 500) }
        }
    }
    if ($titles.Count -lt 1) {
        # 失败时把当时页面上的文字记下来，方便事后看是没跳转还是被别的层挡住
        $dump = @()
        $ue = Get-UiaWindow
        if ($ue) {
            foreach ($x in (Get-AllNodes $ue)) {
                try {
                    if ($x.Current.ControlType.ProgrammaticName -ne 'ControlType.Text') { continue }
                    $nn = $x.Current.Name
                    if ($nn) { $dump += ('[' + $nn + ']') }
                } catch {}
            }
        }
        Write-Log ('    ↳ 当时页面文字：' + (($dump | Select-Object -First 18) -join ' '))
        Write-Log '❌ 分类列表没加载出来'; return 'fail'
    }
    Write-Log ("  → 列表已加载，看到 {0} 条" -f $titles.Count)
    if (Stop-Now) { return 'fail' }

    # 4. 把列表里能看到的条目标题按页码顺序记下来（页面会滚动，按位置数第几条会乱，
    #    所以后面一律按「标题名字」去找，滚到哪儿都不会认错）
    $titles = @($titles | Sort-Object Y)
    $sc2 = Get-ScaleOf $win.Hwnd
    for ($k = 0; $k -lt 6 -and $titles.Count -lt $index; $k++) {
        $before = @($titles | ForEach-Object { $_.Name })
        $rr = Get-RectOf $win.Hwnd
        [void](Scroll-PageCtrl (-1) $true)
        [WxMini2]::Wheel(($rr.Left + [int]($rr.Width / 2)), ($rr.Top + [int]($rr.Height * 0.55)), (-[int](180 * $sc2)))
        if (Sleep-B 400) { return 'fail' }
        $more = @(Get-ItemTitles | Where-Object { $_.Name -ne $catName -and ($分类列表 -notcontains $_.Name) } | Sort-Object Y)
        # 新出现、前面没见过的标题接在后面
        foreach ($m in $more) {
            if ($before -notcontains $m.Name) { $titles += $m }
        }
        if ($more.Count -gt 0 -and (@($more | ForEach-Object { $_.Name }) -join '|') -eq ($before -join '|')) { break }
    }
    if ($titles.Count -lt $index) {
        Write-Log ("    → 这一类只数出 $($titles.Count) 条，没有第 $index 条（本类已看完）")
        return 'end'
    }
    if ($index -lt 1) { Write-Log '❌ 列表是空的'; return 'fail' }

    # 5. 定位第 index 条：按标题名字找到它，滚到可见位置再点
    $want = $titles[$index - 1].Name
    $target = $null
    $lastInfo = ''
    $e2 = Scroll-NodeIntoView $want 'Text' 30
    if ($e2) {
        $b2  = $e2.Current.BoundingRectangle
        $rr2 = Get-RectOf $win.Hwnd
        $cy2 = [int]($b2.Y + $b2.Height / 2)
        $lastInfo = "标题「$want」最后落在 y=$cy2，窗口范围 $($rr2.Top)～$($rr2.Bottom)"
        if ($cy2 -ge ($rr2.Top + [int](60 * $sc2)) -and $cy2 -le ($rr2.Top + $rr2.Height - [int](40 * $sc2))) {
            $target = [pscustomobject]@{ Name = $want; X = [int]$b2.X; Y = [int]$b2.Y; W = [int]$b2.Width; H = [int]$b2.Height }
        }
    } else {
        $lastInfo = "界面上没找到标题「$want」"
    }
    if (-not $target) { Write-Log ("❌ 没能把第 $index 条滚到可见位置（$lastInfo）"); return 'fail' }

    [WxMini2]::Click(($target.X + [int]($target.W / 2)), ($target.Y + [int]($target.H / 2)))
    Write-Log ("  → 已点第 $index 条：$($target.Name)")

    # 6. 等详情页
    $detail = Wait-Node '信息详情' 'Text' 18
    if (-not $detail) {
        Write-Log '⚠ 没等到详情页（可能还在加载），本轮算成功打开列表'
        Start-Sleep -Milliseconds 300
        return 'ok'
    }
    $shown = Find-Node $target.Name 'Text'
    if ($shown) { Write-Log '  → 详情页已打开 ✅' }
    else { Write-Log '  → 详情页已打开（标题和条目名不完全一致，可能点偏了，下轮会重试）' }
    Start-Sleep -Milliseconds 300
    return 'ok'
}

# ---------------- 重新进入小程序 ----------------
function Invoke-Reenter {
    $win = Get-MiniWindow
    if (-not $win) { return $false }
    if (Stop-Now) { return $false }
    Set-WindowStandard $win.Hwnd
    $win = Get-MiniWindow
    [void](Assert-Foreground $win.Hwnd)
    if (Sleep-B 200) { return $false }

    $r = Get-RectOf $win.Hwnd
    if ($r.Width -lt 200 -or $r.Height -lt 200) { return $false }
    if (-not (Open-DotsMenu $win)) { Write-Log '⚠ 三个点菜单没弹出来'; return $false }

    $s = Get-ScaleOf $win.Hwnd
    $item = Find-MenuNode @('重新进入', '重新进入小程序')
    if ($item) {
        [void](Click-Node $item)
        Write-Log '  → 已点「重新进入小程序」'
    } else {
        [WxMini2]::Click(($r.Left + [int](240 * $s)), ($r.Top + [int](310 * $s)))
        Write-Log '  → 已点「重新进入小程序」（坐标兜底）'
    }
    if (Sleep-B ($进入后等待秒 * 1000)) { return $false }

    $win2 = Get-MiniWindow
    if (-not $win2) { return $true }
    Set-WindowStandard $win2.Hwnd
    if (Sleep-B 500) { return $false }
    $stillOpen = Test-MenuOpenUia
    if ($stillOpen) {
        if (Sleep-B 1200) { return $false }
        $stillOpen = Test-MenuOpenUia
    }
    return (-not $stillOpen)
}

# ---------------- 转发小程序到指定群 ----------------
function Invoke-Forward {
    $win = Get-MiniWindow
    if (-not $win) { Write-Log '⚠ 转发失败：小程序窗口不在'; return $false }
    Set-WindowStandard $win.Hwnd
    $win = Get-MiniWindow
    [void](Assert-Foreground $win.Hwnd)
    Start-Sleep -Milliseconds 200

    $r = Get-RectOf $win.Hwnd
    if (-not (Open-DotsMenu $win)) { Write-Log '⚠ 转发失败：三个点菜单没弹出来'; return $false }

    $s = Get-ScaleOf $win.Hwnd
    $fw = Find-MenuNode @('转发给朋友')
    if ($fw) {
        [void](Click-Node $fw)
        Write-Log '  → 已点「转发给朋友」'
    } else {
        [WxMini2]::Click(($r.Left + [int](127 * $s)), ($r.Top + [int](185 * $s)))
        Write-Log '  → 已点「转发给朋友」（坐标兜底）'
    }

    $dlg = $null
    for ($i = 0; $i -lt 24; $i++) {
        Start-Sleep -Milliseconds 400
        $dlg = Get-ShareDialog
        if ($dlg) { break }
    }
    if (-not $dlg) { Write-Log '⚠ 转发失败：转发弹窗没出现'; return $false }
    Start-Sleep -Milliseconds 800

    [void][WxMini2]::ForceForeground($dlg.Hwnd)
    Start-Sleep -Milliseconds 400
    $d = Get-RectOf $dlg.Hwnd
    $ds = Get-ScaleOf $dlg.Hwnd
    $sw = $ds
    $sh = $ds
    $ratio = $d.Width / (794.0 * $ds)
    if ($ratio -gt 0.7 -and $ratio -lt 1.4) { $sw = $ds * $ratio; $sh = $ds * ($d.Height / (610.0 * $ds)) }

    [WxMini2]::Click($d.Left + [int](197 * $sw), $d.Top + [int](60 * $sh))
    Start-Sleep -Milliseconds 400
    # 群名直接用「逐字输入」打进去，不经过剪贴板（剪贴板被占用时那条路会报错）
    try { [System.Windows.Forms.SendKeys]::SendWait('^a') } catch {}
    Start-Sleep -Milliseconds 120
    $typed = $false
    try { [WxMini2]::TypeText($转发群名); $typed = $true } catch { $typed = $false }
    if (-not $typed) {
        if (Set-ClipText $转发群名) {
            Start-Sleep -Milliseconds 150
            try { [System.Windows.Forms.SendKeys]::SendWait('^v') } catch {}
            Write-Log '  · 逐字输入不行，改用剪贴板粘贴'
        } else {
            Write-Log '⚠ 转发失败：群名输不进去（剪贴板被占用，逐字输入也不行），已取消'
            [WxMini2]::Click($d.Left + [int](638 * $sw), $d.Top + [int](550 * $sh))
            Start-Sleep -Milliseconds 500
            return $false
        }
    }
    Start-Sleep -Milliseconds 1200

    [WxMini2]::Click($d.Left + [int](143 * $sw), $d.Top + [int](147 * $sh))
    Start-Sleep -Milliseconds 700

    [WxMini2]::Click($d.Left + [int](501 * $sw), $d.Top + [int](550 * $sh))
    Start-Sleep -Milliseconds 1500

    if (Get-ShareDialog) {
        [WxMini2]::Click($d.Left + [int](638 * $sw), $d.Top + [int](550 * $sh))
        Start-Sleep -Milliseconds 600
        Write-Log '⚠ 转发失败：没找到群或发送没成功（已取消弹窗）'
        return $false
    }
    return $true
}

# ---------------- 主流程 ----------------
Write-Log '================ 开始运行（浏览版）================'
Write-Log ("分类顺序：{0}" -f ($分类列表 -join ' → '))
Write-Log ("每一类逐条浏览，每类最多 {0} 条 | 轮数：{1} | 间隔：{2}秒" -f $每类最多条, $(if ($总轮数 -eq 0) { '无限' } else { $总轮数 }), $间隔秒)
if ($每N轮转发 -gt 0 -and $转发群名) { Write-Log ("转发：每成功 {0} 次，转发两条到群「{1}」（详情页 1 条 + 主页面 1 条）" -f $每N轮转发, $转发群名) }
else { Write-Log '转发：已关闭' }

$win0 = Get-MiniWindow
if (-not $win0) {
    # 没找到就等一会儿，给人留出打开小程序的时间，不直接退出
    Write-Log '⏳ 还没找到小程序窗口，请现在手动打开「基层小微权力监督一点通」小程序（脚本会一直等，最多 60 秒）'
    for ($k = 0; $k -lt 30; $k++) {
        if (Test-EscDown) { Write-Log '检测到 ESC 键，停止运行'; exit 0 }
        Start-Sleep -Seconds 2
        $win0 = Get-MiniWindow
        if ($win0) { Write-Log '✅ 检测到小程序窗口了'; break }
        Write-Log ("  …还在等（已等 {0} 秒）" -f (($k + 1) * 2))
    }
    if (-not $win0) {
        Write-Log '❌ 等了一分钟仍没找到小程序窗口。请先打开小程序（微信里点进去那个页面），再双击启动。'
        exit 1
    }
}
Set-WindowStandard $win0.Hwnd
$sc = Get-ScaleOf $win0.Hwnd
$r0 = Get-RectOf $win0.Hwnd
$scr = [System.Windows.Forms.Screen]::FromHandle($win0.Hwnd)
Write-Log ("屏幕：{0}x{1}（工作区 {2}x{3}），显示缩放 {4}x，共 {5} 个显示器" -f $scr.Bounds.Width, $scr.Bounds.Height, $scr.WorkingArea.Width, $scr.WorkingArea.Height, $sc, [System.Windows.Forms.Screen]::AllScreens.Count)
Write-Log ("小程序窗口已调整为 {0}x{1}（位置 {2},{3}）" -f $r0.Width, $r0.Height, $r0.Left, $r0.Top)
Write-Log '✅ 小程序已在运行，开始自动浏览'
Write-Log '提示：想停下来按一下 ESC 键（随时可停）'

# 有的电脑一进小程序就停在「选择所在地区」页，先把地区点好
if (Test-RegionPage) { [void](Ensure-Region) }

# 上次可能停在某条详情页上，先回首页，不然第一轮点分类点不动
$hasHome = $false
foreach ($c in $分类列表) { if (Find-Node $c 'Text') { $hasHome = $true; break } }
if ((-not $hasHome) -or (Find-Node '信息详情' 'Text')) {
    Write-Log '  → 当前不在首页，先回首页'
    if (Invoke-Reenter) { [void](Wait-HomeReady 45000) }
    Write-Log '  → 下面开始正常浏览'
}

$okCount = 0; $failCount = 0; $fwdCount = 0; $round = 0
$catIdx = 0          # 当前第几个分类
$index  = 1          # 当前分类里的第几条
$doForward = ($每N轮转发 -gt 0 -and [bool]$转发群名)
$nextFwdAt = $每N轮转发

while ($true) {
    if (Test-Path -LiteralPath $stopFile) { $script:stopReason = 'stop.txt'; break }
    if (Test-EscDown) { $script:stopReason = 'ESC'; break }
    $round++
    if ($总轮数 -gt 0 -and $round -gt $总轮数) { break }

    if (-not (Get-MiniWindow)) {
        Write-Log "❌ 第 $round 轮：小程序窗口不见了（可能被关掉了），请重新打开后再跑"
        $failCount++
        if (Wait-Breakable 3) { break }
        continue
    }

    $catName = $分类列表[$catIdx]
    Write-Log ("—— 第 $round 轮：浏览「$catName」第 $index 条（第 $($catIdx + 1)/$($分类列表.Count) 类）——")
    $res = Invoke-Browse $catName $index
    if ($script:stopReason) { break }

    if ($res -eq 'ok') {
        $okCount++
        Write-Log ("第 $round 轮：✅ 完成（累计成功 {0} 次，失败 {1} 次）" -f $okCount, $failCount)
    } elseif ($res -eq 'end') {
        $catIdx++
        $index = 1
        if ($catIdx -ge $分类列表.Count) {
            $catIdx = 0
            Write-Log ("第 $round 轮：✅ 所有分类都浏览完一遍（累计成功 {0} 次，失败 {1} 次），从头再来" -f $okCount, $failCount)
        } else {
            Write-Log ("  → 换下一个分类：「$($分类列表[$catIdx])」，从第 1 条开始")
        }
        if (-not (Invoke-Reenter)) { Write-Log '⚠ 本轮「重新进入小程序」没成功，下一轮继续试' }
        if ($script:stopReason) { break }
        if (Wait-Breakable $间隔秒) { break }
        continue
    } else {
        $failCount++
        Write-Log ("第 $round 轮：❌ 失败（累计成功 {0} 次，失败 {1} 次）" -f $okCount, $failCount)
        $index++   # 失败也往下走，避免卡在同一条
    }

    # 到点该转发了？（每 N 次成功转两条：先在详情页转一条，再回首页转一条主页面）
    $fwdDue = ($res -eq 'ok' -and $doForward -and $okCount -ge $nextFwdAt)
    if ($fwdDue) { $nextFwdAt += $每N轮转发 }

    # 转发①：就在刚看完的详情页上转（老逻辑，保留）
    if ($fwdDue) {
        [void](Sleep-B 600)
        Write-Log ("触发转发①：详情页（已成功 {0} 次）→「{1}」" -f $okCount, $转发群名)
        $fwd1 = $false
        try { $fwd1 = Invoke-Forward } catch { Write-Log ('⚠ 转发出错了（不影响继续浏览）：' + $_.Exception.Message); $fwd1 = $false }
        if ($fwd1) { $fwdCount++; Write-Log ("✅ 转发①成功（累计 $fwdCount 次）") }
        else { Write-Log '⚠ 转发①没成功，不影响继续浏览' }
    }
    if ($script:stopReason) { break }

    if ($总轮数 -gt 0 -and $round -ge $总轮数) { break }

    # 重新进入小程序：顺便把页面刷回首页
    $reOk = $false
    try { $reOk = Invoke-Reenter } catch { $reOk = $false }
    if (-not $reOk) { Write-Log '⚠ 本轮「重新进入小程序」没成功，下一轮继续试' }
    if ($script:stopReason) { break }

    # 转发②：等回到刷新后的首页，再把主页面转一条（首页那一屏）
    if ($fwdDue) {
        $fwdOk = $false
        if ($reOk) {
            if (Wait-HomeReady 45000) {
                [void](Sleep-B 400)
                Write-Log ("触发转发②：主页面（已成功 {0} 次，在首页转发）→「{1}」" -f $okCount, $转发群名)
                try { $fwdOk = Invoke-Forward } catch { Write-Log ('⚠ 转发出错了（不影响继续浏览）：' + $_.Exception.Message); $fwdOk = $false }
            } else {
                Write-Log '⚠ 首页没准备好，转发②先跳过'
            }
        } else {
            Write-Log '⚠ 没能回到首页，转发②先跳过'
        }
        if ($fwdOk) { $fwdCount++; Write-Log ("✅ 转发②成功（累计 $fwdCount 次）") }
        elseif ($reOk) { Write-Log '⚠ 转发②没成功，不影响继续浏览（下个周期再试）' }
    }
    if ($script:stopReason) { break }

    if ($res -eq 'ok') { $index++ }
    if ($index -gt $每类最多条) {
        $catIdx++
        $index = 1
        if ($catIdx -ge $分类列表.Count) { $catIdx = 0; Write-Log '  → 所有分类都跑到上限，从头再来' }
        else { Write-Log ("  → 换下一个分类：「$($分类列表[$catIdx])」") }
    }

    if (Wait-Breakable $间隔秒) { break }
}

if ($script:stopReason -eq 'ESC') { Write-Log '检测到 ESC 键，已停止运行' }
elseif ($script:stopReason -eq 'stop.txt') { Write-Log '检测到 stop.txt，已停止运行' }

Write-Log ("================ 运行结束：成功 {0} 次，失败 {1} 次，转发 {2} 次 ================" -f $okCount, $failCount, $fwdCount)

# 收尾：取消置顶，免得一直压在最上面
$endWin = Get-MiniWindow
if ($endWin) { try { [WxMini2]::Topmost($endWin.Hwnd, $false) } catch {} }
