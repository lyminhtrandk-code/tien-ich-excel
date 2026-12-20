# Trình cài đặt Tiện ích Excel: chép add-in vào thư mục AddIns của người dùng
# và bật nó trong Excel. Không cần quyền quản trị.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$title = 'Tiện ích Excel - Cài đặt'

function Show-Msg([string]$text, [string]$icon = 'Information', [string]$buttons = 'OK') {
    return [System.Windows.Forms.MessageBox]::Show($text, $title,
        [System.Windows.Forms.MessageBoxButtons]::$buttons,
        [System.Windows.Forms.MessageBoxIcon]::$icon)
}

try {
    $src = Join-Path $PSScriptRoot 'TienIchExcel.xlam'
    if (-not (Test-Path $src)) { throw 'Không tìm thấy file TienIchExcel.xlam trong bộ cài.' }

    $ok = Show-Msg ("Cài đặt Tiện ích Excel vào Microsoft Excel trên máy này?`n`n" +
                    "Sau khi cài, Excel có thêm thẻ ""Tiện ích Excel"" trên thanh Ribbon.") 'Question' 'OKCancel'
    if ($ok -ne 'OK') { exit 0 }

    while (Get-Process EXCEL -ErrorAction SilentlyContinue) {
        $r = Show-Msg ("Excel đang mở.`n`nHãy LƯU và ĐÓNG tất cả cửa sổ Excel, rồi bấm Retry để tiếp tục.") 'Warning' 'RetryCancel'
        if ($r -ne 'Retry') { exit 0 }
    }

    $dstDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
    New-Item -ItemType Directory -Force $dstDir | Out-Null
    $dst = Join-Path $dstDir 'TienIchExcel.xlam'
    Copy-Item $src $dst -Force
    Unblock-File $dst

    # Bật add-in qua Excel (Excel tự ghi vào danh sách add-in khi thoát)
    $xl = New-Object -ComObject Excel.Application
    try {
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        $wb = $xl.Workbooks.Add()
        # tắt các bản TienIchExcel.xlam cũ nằm ở thư mục khác
        foreach ($a in $xl.AddIns) {
            if ($a.Name -ieq 'TienIchExcel.xlam' -and $a.FullName -ine $dst -and $a.Installed) { $a.Installed = $false }
        }
        $ai = $xl.AddIns.Add($dst, $false)
        $ai.Installed = $true
        $wb.Close($false)
    } finally {
        $xl.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }

    # Chuẩn hoá danh sách add-in tự mở (OPEN, OPEN1, OPEN2...) trong registry:
    # bỏ mọi bản TienIchExcel.xlam ở chỗ khác, đảm bảo có đúng một bản mới.
    Start-Sleep -Seconds 2
    $ver = $null
    foreach ($v in '16.0', '15.0', '14.0') { if (Test-Path "HKCU:\Software\Microsoft\Office\$v\Excel\Options") { $ver = $v; break } }
    if ($ver) {
        $key = "HKCU:\Software\Microsoft\Office\$ver\Excel\Options"
        $props = Get-ItemProperty $key
        $names = @($props.PSObject.Properties.Name | Where-Object { $_ -match '^OPEN\d*$' } |
                   Sort-Object { if ($_ -eq 'OPEN') { 0 } else { [int]$_.Substring(4) + 1 } })
        $vals = New-Object System.Collections.Generic.List[string]
        $haveNew = $false
        foreach ($n in $names) {
            $v = [string]$props.$n
            if ($v -like '*TienIchExcel.xlam*') {
                if ($v -like "*$dst*" -and -not $haveNew) { $vals.Add($v); $haveNew = $true }
            } else { $vals.Add($v) }
        }
        if (-not $haveNew) { $vals.Add('"' + $dst + '"') }
        foreach ($n in $names) { Remove-ItemProperty $key -Name $n }
        for ($i = 0; $i -lt $vals.Count; $i++) {
            $n = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
            Set-ItemProperty $key -Name $n -Value $vals[$i]
        }
    }

    Show-Msg ("Đã cài đặt xong!`n`nMở Excel, bạn sẽ thấy thẻ ""Tiện ích Excel"" trên thanh Ribbon.`n`n" +
              "Muốn gỡ: trong Excel vào File > Options > Add-ins > Go..., bỏ tích ""Tiện ích Excel"".") | Out-Null
} catch {
    Show-Msg ("Cài đặt không thành công:`n`n" + $_.Exception.Message) 'Error' | Out-Null
    exit 1
}
