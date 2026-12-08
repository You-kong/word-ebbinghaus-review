# 遗忘曲线复习插件 —— 修复「打开此文档时自动显示侧边栏」不生效
#
# 文档里记着插件的登记位置（共享文件夹地址或旧的注册表方式）。换过安装方式、
# 电脑改过名之后，这条记录就对不上了，勾选也就失效。本脚本先备份文档，再删掉
# 文档里本插件的这条记录（word/webextensions/），正文、图片、格式都不动。
# 之后在 Word 里重新勾选一次并保存文档即可。
#
# 用法（先在 Word 里关闭这个文档）：
#   powershell -ExecutionPolicy Bypass -File .\fix-autoshow.ps1 "D:\笔记\小知识.docx"
param([Parameter(Mandatory = $true)][string]$DocPath)

$ErrorActionPreference = 'Stop'
$AddinId = '6e4cb78f-4313-4889-b28d-2e18cbb4d6fc'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$utf8 = New-Object System.Text.UTF8Encoding($false)

$doc = (Resolve-Path -LiteralPath $DocPath).ProviderPath
if ([IO.Path]::GetExtension($doc) -ne '.docx') { Write-Host '只支持 .docx 文档。' -ForegroundColor Yellow; exit 1 }

# Word 打开着这个文档时不能改
try { ([IO.File]::Open($doc, 'Open', 'ReadWrite', 'None')).Close() }
catch { Write-Host '文档正被占用，请先在 Word 里关闭它再运行。' -ForegroundColor Yellow; exit 1 }

function Read-EntryText($entry) {
    $r = New-Object IO.StreamReader($entry.Open(), $utf8)
    try { $r.ReadToEnd() } finally { $r.Close() }
}

# 先检查：有没有插件记录、是不是只有本插件的
$zip = [IO.Compression.ZipFile]::OpenRead($doc)
$webextCount = 0; $otherIds = @()
try {
    foreach ($e in $zip.Entries) {
        if ($e.FullName -notlike 'word/webextensions/*') { continue }
        $webextCount++
        if ($e.FullName -match '^word/webextensions/webextension\d+\.xml$') {
            $text = Read-EntryText $e
            foreach ($m in [regex]::Matches($text, '<we:reference\b[^>]*\bid="([^"]+)"')) {
                if ($m.Groups[1].Value -ne $AddinId) { $otherIds += $m.Groups[1].Value }
            }
        }
    }
} finally { $zip.Dispose() }

if ($webextCount -eq 0) { Write-Host '这个文档里没有插件记录，不需要修复。直接在侧边栏 ⚙ 设置里勾选并保存文档即可。'; exit 0 }
if ($otherIds) {
    Write-Host "文档里还有其他插件的记录（$($otherIds -join ', ')），为避免误删，脚本没有做任何修改。" -ForegroundColor Yellow
    exit 1
}

# 生成去掉插件记录的新文档（先写到临时文件，检查无误再替换）
$tmp = "$doc.fixing"
if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
$src = [IO.Compression.ZipFile]::OpenRead($doc)
$dst = [IO.Compression.ZipFile]::Open($tmp, 'Create')
try {
    foreach ($e in $src.Entries) {
        $name = $e.FullName
        if ($name -like 'word/webextensions/*') { continue }
        $n = $dst.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
        $n.LastWriteTime = $e.LastWriteTime
        $out = $n.Open()
        try {
            if ($name -like '*.rels') {
                $text = Read-EntryText $e
                $text = [regex]::Replace($text, '<Relationship\b[^>]*\bTarget="[^"]*webextensions/[^"]*"[^>]*/>', '')
                $bytes = $utf8.GetBytes($text); $out.Write($bytes, 0, $bytes.Length)
            } elseif ($name -eq '[Content_Types].xml') {
                $text = Read-EntryText $e
                $text = [regex]::Replace($text, '<Override\b[^>]*\bPartName="/word/webextensions/[^"]*"[^>]*/>', '')
                $bytes = $utf8.GetBytes($text); $out.Write($bytes, 0, $bytes.Length)
            } else {
                $in = $e.Open(); try { $in.CopyTo($out) } finally { $in.Close() }
            }
        } finally { $out.Close() }
    }
    $expected = $src.Entries.Count - $webextCount
} finally { $dst.Dispose(); $src.Dispose() }

$check = [IO.Compression.ZipFile]::OpenRead($tmp)
try { $ok = ($check.Entries.Count -eq $expected) -and ($null -ne $check.GetEntry('word/document.xml')) } finally { $check.Dispose() }
if (-not $ok) { Remove-Item -LiteralPath $tmp -Force; Write-Host '生成的新文档检查不通过，原文档没有改动。' -ForegroundColor Red; exit 1 }

# 备份原文档，再替换
$backup = Join-Path ([IO.Path]::GetDirectoryName($doc)) ("{0}.修复前备份-{1}.docx" -f [IO.Path]::GetFileNameWithoutExtension($doc), (Get-Date -Format 'yyyyMMdd-HHmmss'))
Copy-Item -LiteralPath $doc -Destination $backup
Move-Item -LiteralPath $tmp -Destination $doc -Force

Write-Host "已修复。原文档备份在：$backup" -ForegroundColor Green
Write-Host '接下来：用 Word 打开文档 → 今日复习 → ⚙ 设置里勾选「打开此文档时自动显示侧边栏」→ 保存 → 保存文档。'
