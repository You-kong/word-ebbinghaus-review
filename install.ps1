# 遗忘曲线复习插件 —— 安装脚本（Windows PowerShell 5.1）
# 1. 生成只对 localhost 有效的本机证书，并加入“当前用户”的受信任根证书（Windows 会弹窗确认）
# 2. 在 Word 里登记插件清单（HKCU\...\WEF\Developer）
# 3. 开机自动在后台启动本地服务，并立即启动一次
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$AddinId = '6e4cb78f-4313-4889-b28d-2e18cbb4d6fc'
$Port = 3417

function Find-Exe($name, $extra) {
    $c = Get-Command $name -ErrorAction SilentlyContinue
    if ($c) { return $c.Source }
    foreach ($p in $extra) { if ($p -and (Test-Path $p)) { return $p } }
    throw "找不到 $name，请先安装它。"
}

$node = Find-Exe 'node' @()
$gitDir = $null
$git = Get-Command git -ErrorAction SilentlyContinue
if ($git) { $gitDir = Split-Path (Split-Path $git.Source) }
$openssl = Find-Exe 'openssl' @(
    $(if ($gitDir) { Join-Path $gitDir 'mingw64\bin\openssl.exe' }),
    $(if ($gitDir) { Join-Path $gitDir 'usr\bin\openssl.exe' }),
    'C:\Program Files\Git\mingw64\bin\openssl.exe'
)
Write-Host "node:    $node"
Write-Host "openssl: $openssl"

# ---------- 1. 证书 ----------
$certDir = Join-Path $Root 'certs'
New-Item -ItemType Directory -Force $certDir | Out-Null
$leafCrt = Join-Path $certDir 'localhost.crt'
$caCrt = Join-Path $certDir 'ca.crt'

if (-not (Test-Path $leafCrt)) {
    Write-Host '生成本机证书...'
    Push-Location $certDir
    try {
        @'
[req]
distinguished_name = dn
prompt = no
[dn]
CN = Review Addin Local CA
[v3_ca]
basicConstraints = critical, CA:TRUE, pathlen:0
keyUsage = critical, keyCertSign, cRLSign
subjectKeyIdentifier = hash
nameConstraints = critical, permitted;DNS:localhost, permitted;IP:127.0.0.1/255.255.255.255
'@ | Set-Content -Encoding ascii ca.cnf
        @'
[v3_leaf]
basicConstraints = CA:FALSE
keyUsage = critical, digitalSignature, keyEncipherment
extendedKeyUsage = serverAuth
subjectAltName = DNS:localhost, IP:127.0.0.1
authorityKeyIdentifier = keyid
'@ | Set-Content -Encoding ascii leaf.cnf

        & $openssl req -x509 -new -newkey rsa:2048 -nodes -sha256 -days 3650 -keyout ca.key -out ca.crt -config ca.cnf -extensions v3_ca
        if ($LASTEXITCODE) { throw 'CA 证书生成失败' }
        & $openssl req -new -newkey rsa:2048 -nodes -keyout localhost.key -out localhost.csr -subj '/CN=localhost'
        if ($LASTEXITCODE) { throw '证书请求生成失败' }
        & $openssl x509 -req -in localhost.csr -CA ca.crt -CAkey ca.key -CAcreateserial -sha256 -days 3650 -out localhost.crt -extfile leaf.cnf -extensions v3_leaf
        if ($LASTEXITCODE) { throw '证书签发失败' }
    } finally {
        # CA 私钥用完即删：之后这张根证书不能再签发任何新证书
        Remove-Item -ErrorAction SilentlyContinue ca.key, localhost.csr, ca.srl, ca.cnf, leaf.cnf
        Pop-Location
    }
}

$ca = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 $caCrt
$trusted = Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $ca.Thumbprint }
if (-not $trusted) {
    Write-Host '把证书加入受信任根证书（请在弹出的 Windows 安全警告里点“是”）...'
    & certutil.exe -user -addstore Root $caCrt | Out-Null
    $trusted = Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $ca.Thumbprint }
    if (-not $trusted) { throw '证书没有被加入（可能在弹窗里点了“否”）。重新运行本脚本即可。' }
}
Write-Host '证书 OK'

# ---------- 2. 登记插件（共享文件夹目录） ----------
# Word 桌面版的正规旁加载方式：把只含 manifest.xml 的文件夹共享出来（仅当前用户可读），
# 再把它加为 Word 的“受信任的加载项目录”。
$catalogDir = Join-Path $Root 'catalog'
New-Item -ItemType Directory -Force $catalogDir | Out-Null
Copy-Item (Join-Path $Root 'manifest.xml') (Join-Path $catalogDir 'manifest.xml') -Force

$shareName = 'ReviewAddinCatalog'
$me = "$env:USERDOMAIN\$env:USERNAME"
$share = Get-SmbShare -Name $shareName -ErrorAction SilentlyContinue
if ($share -and $share.Path -ne $catalogDir) {
    Write-Host "共享 $shareName 指向旧位置 $($share.Path)，需要更新"
    $share = $null
}
if (-not $share) {
    Write-Host "创建本机共享 \\$env:COMPUTERNAME\$shareName（需要管理员权限，请在 UAC 弹窗里点“是”）..."
    $cmd = @"
`$ErrorActionPreference = 'Stop'
if (Get-SmbShare -Name '$shareName' -ErrorAction SilentlyContinue) { Remove-SmbShare -Name '$shareName' -Force }
New-SmbShare -Name '$shareName' -Path '$catalogDir' -ReadAccess '$me' -Description 'Word review add-in catalog' | Out-Null
"@
    $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($cmd))
    try {
        Start-Process powershell.exe -Verb RunAs -Wait -WindowStyle Hidden -ArgumentList '-NoProfile', '-EncodedCommand', $enc
    } catch {
        throw '没有获得管理员权限（UAC 弹窗点了“否”）。重新运行本脚本即可。'
    }
    if (-not (Get-SmbShare -Name $shareName -ErrorAction SilentlyContinue)) { throw '共享创建失败。' }
}
$catalogUrl = "\\$env:COMPUTERNAME\$shareName"

$tc = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs'
$catalogId = '{9f1c2b7e-4d3a-4c55-9a0e-3b6f2d8e7a41}'
$key = Join-Path $tc $catalogId
New-Item -Force $key | Out-Null
New-ItemProperty -Path $key -Name 'Id' -Value $catalogId -PropertyType String -Force | Out-Null
New-ItemProperty -Path $key -Name 'Url' -Value $catalogUrl -PropertyType String -Force | Out-Null
New-ItemProperty -Path $key -Name 'Flags' -Value 1 -PropertyType DWord -Force | Out-Null

# 清掉旧版本用的“开发人员加载项”登记，避免同一个插件出现两次
$dev = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
if (Get-ItemProperty -Path $dev -Name $AddinId -ErrorAction SilentlyContinue) { Remove-ItemProperty -Path $dev -Name $AddinId }
Write-Host "插件目录已登记到 Word：$catalogUrl"

# ---------- 3. 开机自启 + 立即启动 ----------
$vbs = Join-Path $Root 'start-server.vbs'
$serverJs = Join-Path $Root 'server.js'
@"
' 在后台（无窗口）启动复习插件服务
CreateObject("WScript.Shell").Run """$node"" ""$serverJs""", 0, False
"@ | Set-Content -Encoding Unicode $vbs

$startup = [Environment]::GetFolderPath('Startup')
$lnkPath = Join-Path $startup '遗忘曲线复习服务.lnk'
$sh = New-Object -ComObject WScript.Shell
$lnk = $sh.CreateShortcut($lnkPath)
$lnk.TargetPath = "$env:WINDIR\System32\wscript.exe"
$lnk.Arguments = "`"$vbs`""
$lnk.WorkingDirectory = $Root
$lnk.Description = 'Word 遗忘曲线复习插件的本地服务'
$lnk.Save()
Write-Host "已设置开机自启：$lnkPath"

& "$env:WINDIR\System32\wscript.exe" $vbs
Start-Sleep -Milliseconds 1200
try {
    $r = Invoke-WebRequest -UseBasicParsing "https://localhost:$Port/api/ping" -TimeoutSec 5
    Write-Host "服务运行中：https://localhost:$Port  ($($r.StatusCode))"
} catch {
    Write-Warning "服务没有响应：$($_.Exception.Message)"
}

Write-Host ''
Write-Host '安装完成。完全退出 Word 再打开，然后：'
Write-Host '  「插入」→「我的加载项」→ 上方的「共享文件夹」→ 选「遗忘曲线复习」→「添加」'
Write-Host '添加一次后，「开始」选项卡最右边会一直有「复习 → 今日复习」按钮。'
