# 遗忘曲线复习插件 —— 卸载脚本（保留 data\ 里的复习进度）
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$AddinId = '6e4cb78f-4313-4889-b28d-2e18cbb4d6fc'

# 停止后台服务
Get-CimInstance Win32_Process -Filter "Name='node.exe'" |
    Where-Object { $_.CommandLine -like "*$Root\server.js*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force; Write-Host "已停止服务进程 $($_.ProcessId)" }

# 取消开机自启
$lnkPath = Join-Path ([Environment]::GetFolderPath('Startup')) '遗忘曲线复习服务.lnk'
if (Test-Path $lnkPath) { Remove-Item $lnkPath; Write-Host '已取消开机自启' }

# 从 Word 取消登记（受信任目录 + 旧版的开发人员加载项）
$catalogKey = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{9f1c2b7e-4d3a-4c55-9a0e-3b6f2d8e7a41}'
if (Test-Path $catalogKey) { Remove-Item $catalogKey -Recurse; Write-Host '已从 Word 移除插件目录' }
$wef = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
if (Get-ItemProperty -Path $wef -Name $AddinId -ErrorAction SilentlyContinue) {
    Remove-ItemProperty -Path $wef -Name $AddinId
    Write-Host '已从 Word 取消登记'
}

# 删除本机共享（需要管理员权限）
if (Get-SmbShare -Name 'ReviewAddinCatalog' -ErrorAction SilentlyContinue) {
    Write-Host '删除本机共享 ReviewAddinCatalog（请在 UAC 弹窗里点“是”）...'
    try {
        Start-Process powershell.exe -Verb RunAs -Wait -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', "Remove-SmbShare -Name 'ReviewAddinCatalog' -Force"
        Write-Host '已删除共享'
    } catch { Write-Warning '没有获得管理员权限，共享未删除。' }
}

# 移除受信任根证书
$caCrt = Join-Path $Root 'certs\ca.crt'
if (Test-Path $caCrt) {
    $ca = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 $caCrt
    $hit = Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $ca.Thumbprint }
    if ($hit) {
        & certutil.exe -user -delstore Root $ca.Thumbprint | Out-Null
        Write-Host '已移除本机证书'
    }
}

Write-Host '卸载完成。复习进度仍保存在 data\state.json。'
