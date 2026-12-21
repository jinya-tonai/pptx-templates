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
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($outPath, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        function Read-ZipText($zip, $entryName) {
            $entry = $zip.GetEntry($entryName)
            $reader = New-Object System.IO.StreamReader($entry.Open())
            try { return $reader.ReadToEnd() } finally { $reader.Close() }
        }
        function Write-ZipText($zip, $entryName, $text) {
            $old = $zip.GetEntry($entryName)
            if ($old) { $old.Delete() }
            $entry = $zip.CreateEntry($entryName)
            $writer = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
            try { $writer.Write($text) } finally { $writer.Close() }
        }

        # 3a. customUI/customUI14.xml 本体
        $uiXml = [System.IO.File]::ReadAllText((Join-Path $scriptDir 'customUI14.xml'), $utf8)
        Write-ZipText $zip 'customUI/customUI14.xml' $uiXml

        # 3b. [Content_Types].xml に Override を追加
        $ctText = Read-ZipText $zip '[Content_Types].xml'
        if ($ctText -notmatch 'customUI14') {
            [xml]$ct = $ctText
            $ns = $ct.DocumentElement.NamespaceURI
            $ov = $ct.CreateElement('Override', $ns)
            $ov.SetAttribute('PartName', '/customUI/customUI14.xml')
            $ov.SetAttribute('ContentType', 'application/xml')
            $ct.DocumentElement.AppendChild($ov) | Out-Null
            Write-ZipText $zip '[Content_Types].xml' $ct.OuterXml
        }

        # 3c. _rels/.rels にリレーションシップを追加
        $relsText = Read-ZipText $zip '_rels/.rels'
        if ($relsText -notmatch 'customUI14') {
            [xml]$rels = $relsText
            $ns = $rels.DocumentElement.NamespaceURI
            $maxId = 0
            foreach ($rel in $rels.DocumentElement.ChildNodes) {
                if ($rel.Id -match '^rId(\d+)$' -and [int]$Matches[1] -gt $maxId) { $maxId = [int]$Matches[1] }
            }
            $rel = $rels.CreateElement('Relationship', $ns)
            $rel.SetAttribute('Id', 'rId' + ($maxId + 1))
            $rel.SetAttribute('Type', 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility')
            $rel.SetAttribute('Target', 'customUI/customUI14.xml')
            $rels.DocumentElement.AppendChild($rel) | Out-Null
            Write-ZipText $zip '_rels/.rels' $rels.OuterXml
        }
    } finally {
        $zip.Dispose()
    }

    Write-Host "ビルド完了: $outPath"
    Write-Host "読み込み方: PowerPoint の [ファイル] → [オプション] → [アドイン] → 管理 [PowerPoint アドイン] → [設定] → [新規追加] でこのファイルを選ぶ"
} finally {
    Remove-Item -Recurse -Force $tmpDir -ErrorAction SilentlyContinue
}
