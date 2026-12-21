# =====================================================================
# pptx-templates マクロ集を PowerPoint アドイン (.ppam) にビルドする
# ---------------------------------------------------------------------
# 使い方 (Windows + PowerPoint が必要):
#   PowerShell で このファイルのあるフォルダに移動して実行
#     powershell -ExecutionPolicy Bypass -File .\build_ppam.ps1
#   同じフォルダに PptxRules.ppam ができる。
#
# 事前設定 (初回のみ):
#   PowerPoint の [ファイル] → [オプション] → [トラスト センター] →
#   [トラスト センターの設定] → [マクロの設定] で
#   「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」
#   にチェックを入れる (スクリプトからマクロを取り込むために必要)。
#
# 処理内容:
#   1. PptxRules.bas / PptxRulesRibbon.bas を UTF-8 → Shift_JIS に
#      変換する (取り込みは日本語Windowsの文字コードで読まれるため)
#   2. PowerPoint を操作して新規プレゼンテーションに両モジュールを
#      取り込み、アドイン形式 (.ppam) で保存する
#   3. customUI14.xml (リボン定義) を .ppam に埋め込む
# =====================================================================

$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$outPath = Join-Path $scriptDir 'PptxRules.ppam'
$tmpDir = Join-Path $env:TEMP ('pptxrules-build-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmpDir | Out-Null

try {
    # --- 1. 文字コード変換 (UTF-8 → Shift_JIS) ---
    $sjis = [System.Text.Encoding]::GetEncoding(932)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $basFiles = @('PptxRules.bas', 'PptxRulesRibbon.bas')
    foreach ($name in $basFiles) {
        $src = Join-Path $scriptDir $name
        if (-not (Test-Path $src)) { throw "ファイルがありません: $src" }
        $text = [System.IO.File]::ReadAllText($src, $utf8)
        [System.IO.File]::WriteAllText((Join-Path $tmpDir $name), $text, $sjis)
    }

    # --- 2. PowerPoint で .ppam を作る ---
    $pp = New-Object -ComObject PowerPoint.Application
    try {
        $pres = $pp.Presentations.Add()
        try {
            foreach ($name in $basFiles) {
                try {
                    $pres.VBProject.VBComponents.Import((Join-Path $tmpDir $name)) | Out-Null
                } catch {
                    throw "マクロの取り込みに失敗しました。トラスト センターで「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にしてから再実行してください。詳細: $($_.Exception.Message)"
                }
            }
            # 30 = ppSaveAsOpenXMLAddin (.ppam)
            $pres.SaveAs($outPath, 30)
        } finally {
            $pres.Close()
        }
    } finally {
        $pp.Quit()
    }

    # --- 3. リボン定義 (customUI14.xml) を埋め込む ---
    # ZIP を Update モードで書き換えると [Content_Types].xml が末尾に回り、PowerPoint が
    # 「アドインを読み込めませんでした」になる。全エントリを読み、[Content_Types].xml を
    # 先頭にした新しい ZIP を書き直す。
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $parts = @{}
    $src = [System.IO.Compression.ZipFile]::OpenRead($outPath)
    try {
        foreach ($e in $src.Entries) {
            $ms = New-Object System.IO.MemoryStream
            $st = $e.Open(); $st.CopyTo($ms); $st.Close()
            $parts[$e.FullName] = $ms.ToArray()
        }
    } finally { $src.Dispose() }

    # 3a. customUI/customUI14.xml 本体
    $parts['customUI/customUI14.xml'] = [System.IO.File]::ReadAllBytes((Join-Path $scriptDir 'customUI14.xml'))

    # 3b. [Content_Types].xml に Override を追加
    [xml]$ct = $utf8.GetString($parts['[Content_Types].xml'])
    $ov = $ct.CreateElement('Override', $ct.DocumentElement.NamespaceURI)
    $ov.SetAttribute('PartName', '/customUI/customUI14.xml')
    $ov.SetAttribute('ContentType', 'application/xml')
    $ct.DocumentElement.AppendChild($ov) | Out-Null
    $parts['[Content_Types].xml'] = $utf8.GetBytes($ct.OuterXml)

    # 3c. _rels/.rels にリレーションシップを追加
    [xml]$rels = $utf8.GetString($parts['_rels/.rels'])
    $maxId = 0
    foreach ($r in $rels.DocumentElement.ChildNodes) {
        if ($r.Id -match '^rId(\d+)$' -and [int]$Matches[1] -gt $maxId) { $maxId = [int]$Matches[1] }
    }
    $rel = $rels.CreateElement('Relationship', $rels.DocumentElement.NamespaceURI)
    $rel.SetAttribute('Id', 'rId' + ($maxId + 1))
    $rel.SetAttribute('Type', 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility')
    $rel.SetAttribute('Target', 'customUI/customUI14.xml')
    $rels.DocumentElement.AppendChild($rel) | Out-Null
    $parts['_rels/.rels'] = $utf8.GetBytes($rels.OuterXml)

    # 3d. [Content_Types].xml を先頭にして書き出す
    $names = @('[Content_Types].xml') + @($parts.Keys | Where-Object { $_ -ne '[Content_Types].xml' })
    $tmpZip = $outPath + '.tmp'
    $out = [System.IO.Compression.ZipFile]::Open($tmpZip, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($n in $names) {
            $w = $out.CreateEntry($n).Open()
            try { $w.Write($parts[$n], 0, $parts[$n].Length) } finally { $w.Close() }
        }
    } finally { $out.Dispose() }
    Move-Item $tmpZip $outPath -Force

    Write-Host "ビルド完了: $outPath"
    Write-Host "読み込み方: PowerPoint の [ファイル] → [オプション] → [アドイン] → 管理 [PowerPoint アドイン] → [設定] → [新規追加] でこのファイルを選ぶ"
} finally {
    Remove-Item -Recurse -Force $tmpDir -ErrorAction SilentlyContinue
}
