# 쇼핑몰별 → 왼쪽 모니터, WORK_LIVE → 오른쪽 모니터 각각 최대화
# (Excel SDI: 워크북마다 별도 최상위 창 XLMAIN)
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
public class W {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int m);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int m);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
    [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int hh, bool r);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
}
"@

# 창이 뜨고 안정될 시간
Start-Sleep -Milliseconds 1000

# 모니터: 왼쪽(가장 작은 Left), 오른쪽(가장 큰 Left)
$screens  = [System.Windows.Forms.Screen]::AllScreens | Sort-Object { $_.Bounds.Left }
$leftMon  = $screens[0].Bounds
$rightMon = $screens[($screens.Count - 1)].Bounds

# 보이는 Excel(XLMAIN) 창 수집
$global:xlwins = New-Object System.Collections.ArrayList
$cb = [W+EnumProc] {
    param($h, $l)
    if ([W]::IsWindowVisible($h)) {
        $cn = New-Object System.Text.StringBuilder 256
        [W]::GetClassName($h, $cn, 256) | Out-Null
        if ($cn.ToString() -eq "XLMAIN") {
            $tb = New-Object System.Text.StringBuilder 512
            [W]::GetWindowText($h, $tb, 512) | Out-Null
            $t = $tb.ToString()
            if ($t) { [void]$global:xlwins.Add([pscustomobject]@{ H = $h; T = $t }) }
        }
    }
    return $true
}
[W]::EnumWindows($cb, [IntPtr]::Zero) | Out-Null

function Place($h, $mon) {
    [W]::ShowWindow($h, 9) | Out-Null    # SW_RESTORE (최대화 해제)
    [W]::MoveWindow($h, $mon.Left + 60, $mon.Top + 60, 900, 600, $true) | Out-Null
    [W]::ShowWindow($h, 3) | Out-Null    # SW_MAXIMIZE (해당 모니터에 맞춤)
}

$shop = $global:xlwins | Where-Object { $_.T -match "쇼핑몰별" } | Select-Object -First 1
$live = $global:xlwins | Where-Object { $_.T -match "WORK_LIVE\b" } | Select-Object -First 1

if ($shop) { Place $shop.H $leftMon;  Write-Output "쇼핑몰별 → 왼쪽 최대화: $($shop.T)" } else { Write-Output "쇼핑몰별 창 못 찾음" }
if ($live) { Place $live.H $rightMon; Write-Output "WORK_LIVE → 오른쪽 최대화: $($live.T)" } else { Write-Output "WORK_LIVE 창 못 찾음" }
