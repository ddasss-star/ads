# Focus existing CJ (LOIS) tab in any Chrome window via UI Automation.
# Works on the normal default Chrome profile - no CDP / debugging port needed.
# Finds hidden tabs too. Outputs "OK" if a CJ tab was selected, else "NOTFOUND".

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class W {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
    [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);
    [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint t1, uint t2, bool attach);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
}
"@

function Force-Foreground([IntPtr]$hwnd) {
    # Bypass Windows foreground-lock so the window actually comes to front,
    # even when the caller (Excel) is the foreground app. Best-effort only.
    $fg = [W]::GetForegroundWindow()
    $tPid = 0
    $fgThread  = [W]::GetWindowThreadProcessId($fg, [ref]$tPid)
    $curThread = [W]::GetCurrentThreadId()
    $null = [W]::keybd_event(0xA4, 0, 0, [UIntPtr]::Zero)   # ALT down (unlocks SetForegroundWindow)
    $null = [W]::keybd_event(0xA4, 0, 2, [UIntPtr]::Zero)   # ALT up
    $null = [W]::AttachThreadInput($curThread, $fgThread, $true)
    $null = [W]::ShowWindow($hwnd, 3)        # SW_MAXIMIZE (전체화면으로)
    $null = [W]::BringWindowToTop($hwnd)
    $null = [W]::SetForegroundWindow($hwnd)
    $null = [W]::AttachThreadInput($curThread, $fgThread, $false)
}

# Korean title "기업고객시스템" from char codes (avoids encoding issues)
$ko = [char]0xAE30+[char]0xC5C5+[char]0xACE0+[char]0xAC1D+[char]0xC2DC+[char]0xC2A4+[char]0xD15C
$pattern = "$ko|LOIS|loisparcel|cjlogistics"

$root = [System.Windows.Automation.AutomationElement]::RootElement
$cond = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ClassNameProperty, "Chrome_WidgetWin_1")
$wins = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $cond)

$tabCond = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::TabItem)

foreach ($win in $wins) {
    if ($win.Current.Name -notmatch "Chrome") { continue }
    $tabs = $win.FindAll([System.Windows.Automation.TreeScope]::Descendants, $tabCond)
    foreach ($t in $tabs) {
        if ($t.Current.Name -match $pattern) {
            # Step 1: select the tab (the part that actually matters)
            try {
                $sip = $t.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern)
                $sip.Select()
            } catch {
                # in-page element, not a real tab - keep looking
                continue
            }
            # Step 2: best-effort bring window to front (must not change the result)
            try { Force-Foreground ([IntPtr]$win.Current.NativeWindowHandle) } catch { }
            Write-Output "OK"
            exit
        }
    }
}
Write-Output "NOTFOUND"
