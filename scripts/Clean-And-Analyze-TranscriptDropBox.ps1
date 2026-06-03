param(
  [string]$WorkspaceRoot = "",
  [string]$InputDir = "",
  [string]$OutputRoot = "",
  [string]$SkillFile = "",
  [string]$AnalysisPromptFile = "",
  [string[]]$PendingDirNames = @("待分析", "01待分析", "01_待AI分析", "03_待AI分析", "04_待AI分析"),
  [string]$CodexCommand = "codex.cmd",
  [int]$CodexTimeoutMinutes = 120,
  [int]$CodexRetries = 2,
  [string]$OnlyFile = "",
  [switch]$DryRun,
  [switch]$Force
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function U {
  param([string]$Value)
  return [regex]::Unescape($Value)
}

function Write-Step {
  param([string]$Message)
  Write-Host "[transcript-clean-analyze] $Message"
}

function Get-WorkspaceRoot {
  if (-not [string]::IsNullOrWhiteSpace($WorkspaceRoot)) {
    return (Resolve-Path -LiteralPath $WorkspaceRoot).Path
  }
  if ($PSScriptRoot) {
    return (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..\..")).Path
  }
  return (Get-Location).Path
}

$WorkspaceRoot = Get-WorkspaceRoot
if ([string]::IsNullOrWhiteSpace($InputDir)) {
  $InputDir = Join-Path $WorkspaceRoot (U "02_AI\u5206\u6790\u8f93\u5165\u5e93")
}
if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
  $OutputRoot = Join-Path $WorkspaceRoot (U "03_AI\u5206\u6790\u7ed3\u679c\u5e93")
}
if ([string]::IsNullOrWhiteSpace($SkillFile)) {
  $SkillFile = Join-Path (Join-Path $WorkspaceRoot (U "08_\u5de5\u5177\u4e0e\u81ea\u52a8\u5316")) (U "\u9010\u5b57\u7a3f\u6e05\u6d17.skill")
}

$OriginalName = U "\u9010\u5b57\u7a3f\u539f\u6587.txt"
$ProductSegmentedName = U "\u5206\u54c1\u540e\u9010\u5b57\u7a3f.md"
$ProductSegmentedDocxName = U "\u5206\u54c1\u540e\u9010\u5b57\u7a3f.docx"
$ProductSplitPlanName = "_product_split_plan.json"
$CleanMdName = U "\u9010\u5b57\u7a3f\u8bed\u4e49\u6821\u6b63\u7248.md"
$CleanTxtName = U "\u9010\u5b57\u7a3f\u8bed\u4e49\u6821\u6b63\u7248.txt"
$AnalysisName = U "\u8bfe\u7a0b\u9010\u5b57\u7a3f_\u6df1\u5ea6\u5206\u6790.md"
$LiveAnalysisName = U "\u76f4\u64ad\u7a3f_\u6df1\u5ea6\u5206\u6790.md"
$MeetingAnalysisName = U "\u4f1a\u8bae\u9010\u5b57\u7a3f_\u6df1\u5ea6\u5206\u6790.md"
$RunLogName = U "\u8fd0\u884c\u8bb0\u5f55.md"
$AnchorProductLedgerName = U "\u4ea7\u54c1\u4e0a\u65b0\u8bb0\u5f55\u8868.csv"
$AnchorArchiveRootDirName = U "\u4e3b\u64ad\u4ea7\u54c1\u603b\u6863\u6848"
$AnchorArchiveMdName = U "\u4e3b\u64ad\u4ea7\u54c1\u603b\u6587\u6863.md"
$AnchorArchiveDocxName = U "\u4e3b\u64ad\u4ea7\u54c1\u603b\u6587\u6863.docx"
$AnchorArchiveIndexName = "_anchor_product_archive.json"
$NewProductLibraryDirName = U "\u65b0\u54c1\u5851\u54c1\u5b66\u4e60\u5e93"
$NewProductRawName = U "\u65b0\u54c1\u539f\u59cb\u9010\u5b57\u7a3f.md"
$NewProductCleanName = U "\u65b0\u54c1\u6e05\u6d17\u540e\u9010\u5b57\u7a3f.md"
$NewProductAnalysisName = U "\u65b0\u54c1\u5851\u54c1\u903b\u8f91\u5206\u6790.md"
$NewProductDocxName = U "\u65b0\u54c1\u5851\u54c1\u5b66\u4e60\u6587\u6863.docx"
$PromptDirName = "_prompts"
$DoneMarkerName = ".cleaned_and_analyzed.json"
$SupportedExtensions = @(".doc", ".docx", ".txt", ".md")
$PromptRoot = Join-Path (Join-Path $WorkspaceRoot (U "07_\u63d0\u793a\u8bcd\u4e0e\u6a21\u677f")) (U "\u63d0\u793a\u8bcd")
$DefaultCoursePromptFile = Join-Path $PromptRoot (U "\u8bfe\u7a0b\u9010\u5b57\u7a3f_\u6df1\u5ea6\u5206\u6790\u63d0\u793a\u8bcd_V2.md")
$LivePromptFile = Join-Path $PromptRoot (U "\u76f4\u64ad\u7a3f\u6df1\u5ea6\u5206\u6790\u63d0\u793a\u8bcd.md")

function Get-SafeName {
  param([string]$Name)
  $value = if ([string]::IsNullOrWhiteSpace($Name)) { "untitled" } else { $Name }
  foreach ($char in [System.IO.Path]::GetInvalidFileNameChars()) {
    $value = $value.Replace([string]$char, "_")
  }
  $value = ($value -replace "\s+", " ").Trim()
  if ($value.Length -gt 100) { $value = $value.Substring(0, 100).Trim() }
  if ([string]::IsNullOrWhiteSpace($value)) { return "untitled" }
  return $value
}

function Join-PathParts {
  param(
    [string]$Root,
    [string[]]$Parts
  )
  $path = $Root
  foreach ($part in $Parts) {
    if (-not [string]::IsNullOrWhiteSpace($part)) {
      $path = Join-Path $path $part
    }
  }
  return $path
}

function Get-RelativeParts {
  param(
    [string]$Path,
    [string]$Root
  )
  $fullRoot = [System.IO.Path]::GetFullPath($Root).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
  $fullPath = [System.IO.Path]::GetFullPath($Path)
  $rootPrefix = $fullRoot + [System.IO.Path]::DirectorySeparatorChar
  if (-not $fullPath.StartsWith($rootPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Path is not under root. Path=$Path Root=$Root"
  }
  $relative = $fullPath.Substring($rootPrefix.Length)
  if ([string]::IsNullOrWhiteSpace($relative)) { return @() }
  return @($relative -split '[\\/]')
}

function Get-UniqueFilePath {
  param([string]$Path)
  if (-not (Test-Path -LiteralPath $Path)) { return $Path }

  $dir = [System.IO.Path]::GetDirectoryName($Path)
  $base = [System.IO.Path]::GetFileNameWithoutExtension($Path)
  $ext = [System.IO.Path]::GetExtension($Path)
  $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
  $candidate = Join-Path $dir ("{0}_已分析_{1}{2}" -f $base, $stamp, $ext)
  $counter = 2
  while (Test-Path -LiteralPath $candidate) {
    $candidate = Join-Path $dir ("{0}_已分析_{1}_{2}{3}" -f $base, $stamp, $counter, $ext)
    $counter += 1
  }
  return $candidate
}

function Get-OutputCategory {
  param([string]$SourceCategory)
  switch ($SourceCategory) {
    (U "\u76f4\u64ad\u9010\u5b57\u7a3f") { return (U "\u4e3b\u64ad\u76f4\u64ad\u7a3f\u5206\u6790") }
    (U "\u8bfe\u7a0b\u9010\u5b57\u7a3f") { return (U "\u8bfe\u7a0b\u6df1\u5ea6\u5206\u6790") }
    (U "\u4f1a\u8bae\u9010\u5b57\u7a3f") { return (U "\u4f1a\u8bae\u590d\u76d8\u5206\u6790") }
    default { return $SourceCategory }
  }
}

function Get-AnalysisPromptFile {
  param([string]$SourceCategory)
  if (-not [string]::IsNullOrWhiteSpace($AnalysisPromptFile)) {
    return $AnalysisPromptFile
  }
  if ($SourceCategory -eq (U "\u76f4\u64ad\u9010\u5b57\u7a3f")) {
    return $LivePromptFile
  }
  return $DefaultCoursePromptFile
}

function Get-AnalysisFileName {
  param([string]$SourceCategory)
  switch ($SourceCategory) {
    (U "\u76f4\u64ad\u9010\u5b57\u7a3f") { return $LiveAnalysisName }
    (U "\u4f1a\u8bae\u9010\u5b57\u7a3f") { return $MeetingAnalysisName }
    default { return $AnalysisName }
  }
}

function Get-InferredAnchorName {
  param([string]$DocumentName)
  $name = if ([string]::IsNullOrWhiteSpace($DocumentName)) { "" } else { $DocumentName.Trim() }
  $name = $name -replace '^\s*\d{6,14}[-_ ]*', ''
  $name = $name -replace '[-_ ]*\d{6,14}.*$', ''
  $name = $name -replace '(大场)?直播.*$', ''
  $name = $name -replace '(专场|逐字稿|文本).*$', ''
  $name = $name.Trim(' ', '-', '_', '，', ',', '。')
  if ([string]::IsNullOrWhiteSpace($name)) { return (U "\u672a\u5206\u7c7b\u4e3b\u64ad") }
  return (Get-SafeName $name)
}

function Get-TranscriptTask {
  param([System.IO.FileInfo]$File)

  $parts = Get-RelativeParts -Path $File.FullName -Root $InputDir
  if ($parts.Count -lt 2) { return $null }

  $pendingIndex = -1
  for ($i = 0; $i -lt $parts.Count - 1; $i += 1) {
    if ($PendingDirNames -contains $parts[$i]) {
      $pendingIndex = $i
      break
    }
  }
  if ($pendingIndex -lt 0) { return $null }

  $officialRelParts = New-Object System.Collections.Generic.List[string]
  for ($i = 0; $i -lt $parts.Count; $i += 1) {
    if ($i -ne $pendingIndex) {
      $officialRelParts.Add($parts[$i])
    }
  }

  $inputLeaf = Split-Path -Leaf ([System.IO.Path]::GetFullPath($InputDir).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar))
  $knownSourceCategories = @(
    (U "\u76f4\u64ad\u9010\u5b57\u7a3f"),
    (U "\u8bfe\u7a0b\u9010\u5b57\u7a3f"),
    (U "\u4f1a\u8bae\u9010\u5b57\u7a3f")
  )
  $sourceCategory = ""
  $resultStartIndex = 1
  $sourceTargetRoot = $InputDir

  if ($knownSourceCategories -contains $inputLeaf) {
    $sourceCategory = $inputLeaf
    $resultStartIndex = 0
  } elseif ($officialRelParts.Count -ge 2 -and ($knownSourceCategories -contains $officialRelParts[0])) {
    $sourceCategory = $officialRelParts[0]
    $resultStartIndex = 1
  } else {
    $fullParts = @([System.IO.Path]::GetFullPath($File.FullName) -split '[\\/]')
    $sourceIndex = -1
    for ($i = 0; $i -lt $fullParts.Count; $i += 1) {
      if ($knownSourceCategories -contains $fullParts[$i]) {
        $sourceIndex = $i
        break
      }
    }
    if ($sourceIndex -ge 0) {
      $sourceCategory = $fullParts[$sourceIndex]
      $sourceTargetRoot = if ($fullParts[0] -match '^[A-Za-z]:$') { "$($fullParts[0])\" } else { $fullParts[0] }
      for ($i = 1; $i -le $sourceIndex; $i += 1) {
        $sourceTargetRoot = Join-Path $sourceTargetRoot $fullParts[$i]
      }
      $officialRelParts.Clear()
      for ($i = $sourceIndex + 1; $i -lt $fullParts.Count; $i += 1) {
        if ($PendingDirNames -notcontains $fullParts[$i]) {
          $officialRelParts.Add($fullParts[$i])
        }
      }
      $resultStartIndex = 0
    }
  }

  if ([string]::IsNullOrWhiteSpace($sourceCategory) -or $officialRelParts.Count -lt 2) {
    throw "Pending file must have a source category and file name: $($File.FullName)"
  }

  $sourceTargetPath = Join-PathParts -Root $sourceTargetRoot -Parts $officialRelParts.ToArray()

  $resultRelParts = New-Object System.Collections.Generic.List[string]
  $resultRelParts.Add((Get-OutputCategory $sourceCategory))
  if (($knownSourceCategories -contains $inputLeaf) -and $officialRelParts.Count -eq 1) {
    $resultRelParts.Add((Get-InferredAnchorName $File.BaseName))
  }
  for ($i = $resultStartIndex; $i -lt $officialRelParts.Count - 1; $i += 1) {
    $resultRelParts.Add($officialRelParts[$i])
  }
  $resultRelParts.Add((Get-SafeName $File.BaseName))
  $outputDir = Join-PathParts -Root $OutputRoot -Parts $resultRelParts.ToArray()

  return [PSCustomObject]@{
    SourceCategory = $sourceCategory
    OutputDir = $outputDir
    SourceTargetPath = $sourceTargetPath
    AnalysisPromptFile = Get-AnalysisPromptFile $sourceCategory
    AnalysisFileName = Get-AnalysisFileName $sourceCategory
  }
}

function Wait-FileStable {
  param(
    [string]$Path,
    [int]$Checks = 4,
    [int]$DelaySeconds = 2
  )

  $lastLength = -1
  $stable = 0
  while ($stable -lt $Checks) {
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    try {
      $item = Get-Item -LiteralPath $Path
      $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
      $stream.Dispose()
      if ($item.Length -eq $lastLength) {
        $stable += 1
      } else {
        $lastLength = $item.Length
        $stable = 0
      }
    } catch {
      $stable = 0
    }
    Start-Sleep -Seconds $DelaySeconds
  }
  return $true
}

function Test-ZipFile {
  param([string]$Path)
  $stream = [System.IO.File]::OpenRead($Path)
  try {
    if ($stream.Length -lt 4) { return $false }
    $bytes = New-Object byte[] 4
    [void]$stream.Read($bytes, 0, 4)
    return ($bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B)
  } finally {
    $stream.Dispose()
  }
}

function Read-DocxText {
  param([string]$Path)
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
  try {
    $entry = $zip.GetEntry("word/document.xml")
    if ($null -eq $entry) {
      throw "word/document.xml not found: $Path"
    }
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try {
      [xml]$xml = $reader.ReadToEnd()
    } finally {
      $reader.Dispose()
    }
  } finally {
    $zip.Dispose()
  }

  $namespace = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
  $namespace.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")

  $paragraphs = New-Object System.Collections.Generic.List[string]
  foreach ($paragraph in $xml.SelectNodes("//w:body//w:p", $namespace)) {
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($textNode in $paragraph.SelectNodes(".//w:t", $namespace)) {
      if ($null -ne $textNode.InnerText) {
        $parts.Add($textNode.InnerText)
      }
    }
    $line = (($parts -join "") -replace "\s+", " ").Trim()
    if (-not [string]::IsNullOrWhiteSpace($line)) {
      $paragraphs.Add($line)
    }
  }
  return ($paragraphs -join "`r`n`r`n").Trim()
}

function Read-PlainText {
  param([string]$Path)
  $utf8 = New-Object System.Text.UTF8Encoding($false, $true)
  try {
    return [System.IO.File]::ReadAllText($Path, $utf8)
  } catch {
    $gbk = [System.Text.Encoding]::GetEncoding("GB18030")
    return [System.IO.File]::ReadAllText($Path, $gbk)
  }
}

function Read-TranscriptText {
  param([string]$Path)
  $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
  if (($extension -eq ".docx" -or $extension -eq ".doc") -and (Test-ZipFile $Path)) {
    return Read-DocxText $Path
  }
  if ($extension -eq ".txt" -or $extension -eq ".md") {
    return Read-PlainText $Path
  }
  throw "Unsupported or legacy binary Word file. Please save as .docx first: $Path"
}

function Split-TranscriptParagraphs {
  param([string]$Text)

  $rawParagraphs = @($Text -split "(\r?\n){2,}" | ForEach-Object { $_.Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
  $needsSemanticSplit = ($rawParagraphs.Count -lt 8)
  if (-not $needsSemanticSplit) {
    foreach ($paragraph in $rawParagraphs) {
      if ($paragraph.Length -gt 1600) {
        $needsSemanticSplit = $true
        break
      }
    }
  }
  if (-not $needsSemanticSplit) {
    return $rawParagraphs
  }

  $sentences = New-Object System.Collections.Generic.List[string]
  foreach ($paragraph in $rawParagraphs) {
    $normalized = ($paragraph -replace "\s+", " ").Trim()
    if ([string]::IsNullOrWhiteSpace($normalized)) { continue }
    $matches = [regex]::Matches($normalized, '.+?(?:[。！？!?]+|$)')
    foreach ($match in $matches) {
      $sentence = $match.Value.Trim()
      if (-not [string]::IsNullOrWhiteSpace($sentence)) {
        $sentences.Add($sentence)
      }
    }
  }

  $splitMarkers = @(
    "好，我们先给大家上架",
    "我们先给大家上架",
    "先给大家上",
    "接下来",
    "我们再来看",
    "再给大家看",
    "这个哈",
    "这个呢",
    "这一款",
    "这个产品",
    "这个梳子",
    "这个酸奶",
    "这个鲜花饼",
    "这个鞋",
    "这个袜子",
    "这个泡脚包",
    "这个面膜",
    "这个口红",
    "来，我们看",
    "来这个",
    "来白",
    "三二一",
    "上车",
    "一号链接",
    "链接"
  )

  $segments = New-Object System.Collections.Generic.List[string]
  $current = New-Object System.Collections.Generic.List[string]
  $currentLength = 0
  foreach ($sentence in $sentences) {
    $startsNew = $false
    if ($current.Count -gt 0) {
      foreach ($marker in $splitMarkers) {
        if ($sentence.Contains($marker)) {
          $startsNew = $true
          break
        }
      }
    }
    if ($current.Count -gt 0 -and ($startsNew -or ($currentLength + $sentence.Length) -gt 700)) {
      $segments.Add((($current.ToArray()) -join " ").Trim())
      $current.Clear()
      $currentLength = 0
    }
    $current.Add($sentence)
    $currentLength += $sentence.Length
  }
  if ($current.Count -gt 0) {
    $segments.Add((($current.ToArray()) -join " ").Trim())
  }

  return @($segments.ToArray() | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
}

function Read-SkillMarkdown {
  param([string]$Path)
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
  try {
    $entry = $zip.GetEntry("transcript-cleaning/SKILL.md")
    if ($null -eq $entry) {
      $entry = $zip.GetEntry("transcript-cleaning\SKILL.md")
    }
    if ($null -eq $entry) {
      throw "transcript-cleaning/SKILL.md not found in skill package: $Path"
    }
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try {
      return $reader.ReadToEnd()
    } finally {
      $reader.Dispose()
    }
  } finally {
    $zip.Dispose()
  }
}

function Invoke-CodexExec {
  param(
    [string]$Prompt,
    [string]$WorkingDirectory,
    [string]$PromptPath,
    [string]$StdoutPath,
    [string]$StderrPath
  )

  Set-Content -LiteralPath $PromptPath -Value $Prompt -Encoding UTF8
  $maxAttempts = [Math]::Max(1, $CodexRetries)
  $lastError = $null

  for ($attempt = 1; $attempt -le $maxAttempts; $attempt += 1) {
    if (Test-Path -LiteralPath $StdoutPath) { Remove-Item -LiteralPath $StdoutPath -Force }
    if (Test-Path -LiteralPath $StderrPath) { Remove-Item -LiteralPath $StderrPath -Force }

    $quotedCommand = $CodexCommand.Replace('"', '""')
    $quotedPrompt = $PromptPath.Replace('"', '""')
    $quotedStdout = $StdoutPath.Replace('"', '""')
    $quotedStderr = $StderrPath.Replace('"', '""')
    $commandLine = "/d /s /c """"$quotedCommand"" exec --skip-git-repo-check < ""$quotedPrompt"" > ""$quotedStdout"" 2> ""$quotedStderr"""""

    Write-Step "Codex attempt $attempt / $maxAttempts"
    $process = Start-Process -FilePath "cmd.exe" `
      -ArgumentList $commandLine `
      -WorkingDirectory $WorkingDirectory `
      -WindowStyle Hidden `
      -PassThru

    $timeoutMs = [Math]::Max(1, $CodexTimeoutMinutes) * 60 * 1000
    if (-not $process.WaitForExit($timeoutMs)) {
      try { $process.Kill() } catch {}
      $lastError = "Codex CLI timed out after $CodexTimeoutMinutes minutes."
    } elseif ($process.ExitCode -ne 0) {
      $stderr = if (Test-Path -LiteralPath $StderrPath) { Get-Content -LiteralPath $StderrPath -Raw -Encoding UTF8 -ErrorAction SilentlyContinue } else { "" }
      $lastError = "Codex CLI failed with exit code $($process.ExitCode). Stderr: $stderr"
    } elseif (-not (Test-Path -LiteralPath $StdoutPath)) {
      $lastError = "Codex CLI did not create output file: $StdoutPath"
    } else {
      $content = (Get-Content -LiteralPath $StdoutPath -Raw -Encoding UTF8).Trim()
      if (-not [string]::IsNullOrWhiteSpace($content)) {
        return $content
      }
      $lastError = "Codex CLI output is empty."
    }

    if ($attempt -lt $maxAttempts) {
      Write-Step "Codex failed on attempt $attempt. Retrying in 10 seconds..."
      Start-Sleep -Seconds 10
    }
  }

  throw $lastError
}

function New-ProductSplitPrompt {
  param(
    [string]$DocumentName,
    [string[]]$Paragraphs
  )

  $numbered = New-Object System.Collections.Generic.List[string]
  for ($i = 0; $i -lt $Paragraphs.Count; $i += 1) {
    $numbered.Add(("P{0}: {1}" -f ($i + 1), $Paragraphs[$i]))
  }
  $numberedText = $numbered -join "`r`n`r`n"

  return @"
你只需要输出 JSON，不要输出 Markdown，不要输出解释，不要调用工具，不要编辑本地文件。

任务：给直播逐字稿做“产品分品边界识别”。

重要铁律：
1. 你不能改写、清洗、删减、补充任何原文。
2. 你只需要判断“从第几段开始进入某个产品/福利品/专场品”。
3. 后续脚本会按你给出的段落编号搬运原文，所以你的输出只能是结构化边界，不要复制原文。
4. 同一个产品中间如果没有切到别的产品，不要重复拆成多个产品。
5. 如果产品返场，标题可以写“产品名（返场）”。
6. 开场闲聊、未进入明确产品前的内容，可以用“开场/过渡”。
7. 只要识别到新的明确物品、新商品、新福利品、新链接、新演示对象、新试用品，就必须新开一个 segment。
8. 不要把多个商品混在同一个产品标题下。宁愿把明显的新物品分出来，也不要漏掉。
9. 如果中间是聊天、文化内容、家乡内容、下播过渡，但不是正在讲某个商品，可以单独用“聊天/过渡”“文化内容”“家乡樱桃/过渡”“下播过渡”等标题。
10. 如果同一个商品后面再次拿出来讲，使用“产品名（返场）”。

常见新物品信号：
- “这个/这一款/接下来/我们再来看/再给大家看/上架/上车/一号链接/三二一”
- 开始演示新的实物、试吃新的食品、试穿新的鞋服、试色新的彩妆、讲新的价格机制
- 从梳子切到酸奶、鲜花饼、口红、鞋、袜子、泡脚包、面膜等，都必须分开

输出 JSON 格式必须严格如下：

{
  "document": "$DocumentName",
  "segments": [
    { "start": 1, "title": "产品名或开场/过渡" },
    { "start": 12, "title": "下一个产品名" }
  ]
}

要求：
- start 必须是整数，对应下面的 P 段落编号。
- 第一个 segment 的 start 必须是 1。
- start 必须递增。
- title 要短，直接写产品名，不要写分析判断。
- 不要输出 end，脚本会自动算。

待识别段落：

$numberedText
"@
}

function ConvertFrom-JsonObject {
  param([string]$Text)
  $trimmed = $Text.Trim()
  if ($trimmed.StartsWith('```')) {
    $trimmed = $trimmed -replace '^\s*```(?:json)?\s*', ''
    $trimmed = $trimmed -replace '\s*```\s*$', ''
  }
  return $trimmed | ConvertFrom-Json
}

function ConvertTo-ProductSegmentedTranscript {
  param(
    [string]$DocumentName,
    [string[]]$Paragraphs,
    [object]$Plan
  )

  if ($null -eq $Plan.segments -or $Plan.segments.Count -eq 0) {
    throw "Product split plan has no segments."
  }

  $segments = @($Plan.segments | Sort-Object { [int]$_.start })
  if ([int]$segments[0].start -ne 1) {
    $segments = @([PSCustomObject]@{ start = 1; title = (U "\u5f00\u573a/\u8fc7\u6e21") }) + $segments
    $segments = @($segments | Sort-Object { [int]$_.start })
  }

  $lines = New-Object System.Collections.Generic.List[string]
  $lines.Add("# $DocumentName 分品后逐字稿")
  $lines.Add("")
  $lines.Add("> 本文只按产品添加标题并搬运原始段落，不对原文做清洗、改写、删减或补充。")

  for ($i = 0; $i -lt $segments.Count; $i += 1) {
    $start = [Math]::Max(1, [int]$segments[$i].start)
    $end = if ($i -lt $segments.Count - 1) { [int]$segments[$i + 1].start - 1 } else { $Paragraphs.Count }
    if ($start -gt $Paragraphs.Count) { continue }
    $end = [Math]::Min($end, $Paragraphs.Count)
    if ($end -lt $start) { continue }

    $title = [string]$segments[$i].title
    if ([string]::IsNullOrWhiteSpace($title)) {
      $title = U "\u672a\u660e\u786e\u4ea7\u54c1"
    }

    $lines.Add("")
    $lines.Add("## $title")
    $lines.Add("")
    for ($p = $start; $p -le $end; $p += 1) {
      $lines.Add($Paragraphs[$p - 1])
      $lines.Add("")
    }
  }

  return ($lines -join "`r`n").Trim()
}

function Get-ProductSegments {
  param(
    [string[]]$Paragraphs,
    [object]$Plan
  )

  if ($null -eq $Plan.segments -or $Plan.segments.Count -eq 0) {
    throw "Product split plan has no segments."
  }

  $segments = @($Plan.segments | Sort-Object { [int]$_.start })
  if ([int]$segments[0].start -ne 1) {
    $segments = @([PSCustomObject]@{ start = 1; title = (U "\u5f00\u573a/\u8fc7\u6e21") }) + $segments
    $segments = @($segments | Sort-Object { [int]$_.start })
  }

  $result = New-Object System.Collections.Generic.List[object]
  for ($i = 0; $i -lt $segments.Count; $i += 1) {
    $start = [Math]::Max(1, [int]$segments[$i].start)
    $end = if ($i -lt $segments.Count - 1) { [int]$segments[$i + 1].start - 1 } else { $Paragraphs.Count }
    if ($start -gt $Paragraphs.Count) { continue }
    $end = [Math]::Min($end, $Paragraphs.Count)
    if ($end -lt $start) { continue }

    $title = [string]$segments[$i].title
    if ([string]::IsNullOrWhiteSpace($title)) {
      $title = U "\u672a\u660e\u786e\u4ea7\u54c1"
    }

    $segmentParagraphs = New-Object System.Collections.Generic.List[string]
    for ($p = $start; $p -le $end; $p += 1) {
      $segmentParagraphs.Add($Paragraphs[$p - 1])
    }

    $result.Add([PSCustomObject]@{
      Title = $title
      Start = $start
      End = $end
      Text = (($segmentParagraphs.ToArray()) -join "`r`n`r`n").Trim()
    })
  }
  return @($result.ToArray())
}

function Get-CanonicalProductName {
  param([string]$Title)
  $name = if ([string]::IsNullOrWhiteSpace($Title)) { "" } else { $Title.Trim() }
  $name = $name -replace '\s+', ''
  $name = $name -replace '[（(]\s*返场\s*[）)]', ''
  $name = $name -replace '^(新品|福利品|产品|商品|链接)[:：-]?', ''
  return $name.Trim()
}

function Get-UniqueProductSegments {
  param([object[]]$ProductSegments)

  $seen = @{}
  $result = New-Object System.Collections.Generic.List[object]
  foreach ($segment in $ProductSegments) {
    if (-not (Test-ProductTitle $segment.Title)) { continue }
    $productName = Get-CanonicalProductName $segment.Title
    if ([string]::IsNullOrWhiteSpace($productName)) { continue }
    if ($seen.ContainsKey($productName)) { continue }
    $seen[$productName] = $true
    $result.Add($segment)
  }
  return @($result.ToArray())
}

function Test-ProductTitle {
  param([string]$Title)
  $name = Get-CanonicalProductName $Title
  if ([string]::IsNullOrWhiteSpace($name)) { return $false }
  $nonProductPatterns = @(
    '开场',
    '过渡',
    '聊天',
    '文化',
    '下播',
    '结尾',
    '互动',
    '抽奖',
    '家乡',
    '樱桃/过渡',
    '未明确产品'
  )
  foreach ($pattern in $nonProductPatterns) {
    if ($name.Contains($pattern)) { return $false }
  }
  return $true
}

function Get-AnchoreLedgerPath {
  param([string]$OutputDir)
  $anchorDir = Split-Path -Parent $OutputDir
  return Join-Path $anchorDir $AnchorProductLedgerName
}

function Import-ProductLedger {
  param([string]$Path)
  if (-not (Test-Path -LiteralPath $Path)) { return @() }
  return @(Import-Csv -LiteralPath $Path -Encoding UTF8)
}

function Export-ProductLedger {
  param(
    [string]$Path,
    [object[]]$Rows
  )
  $dir = Split-Path -Parent $Path
  New-Item -ItemType Directory -Path $dir -Force | Out-Null
  $Rows | Sort-Object 产品名 | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
}

function Set-ProductLedgerAnalysisPath {
  param(
    [string]$LedgerPath,
    [string]$ProductName,
    [string]$AnalysisPath
  )
  $rows = @(Import-ProductLedger $LedgerPath)
  foreach ($row in $rows) {
    if ($row.产品名 -eq $ProductName) {
      $row.新品分析文档 = $AnalysisPath
    }
  }
  Export-ProductLedger -Path $LedgerPath -Rows $rows
}

function Get-AnchorArchiveRootDir {
  param([string]$OutputDir)
  $anchorDir = Split-Path -Parent $OutputDir
  return Join-Path $anchorDir $AnchorArchiveRootDirName
}

function Get-AnchorArchiveDir {
  param(
    [string]$OutputDir,
    [string]$AnchorName
  )
  return (Join-Path (Get-AnchorArchiveRootDir -OutputDir $OutputDir) (Get-SafeName $AnchorName))
}

function Get-AnchorArchiveIndexPath {
  param(
    [string]$OutputDir,
    [string]$AnchorName
  )
  return (Join-Path (Get-AnchorArchiveDir -OutputDir $OutputDir -AnchorName $AnchorName) $AnchorArchiveIndexName)
}

function Import-AnchorArchiveIndex {
  param([string]$Path)
  if (-not (Test-Path -LiteralPath $Path)) { return @{} }
  $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
  if ([string]::IsNullOrWhiteSpace($raw)) { return @{} }
  $json = ConvertFrom-Json $raw
  $map = @{}
  foreach ($property in $json.PSObject.Properties) {
    $map[$property.Name] = $property.Value
  }
  return $map
}

function Export-AnchorArchiveIndex {
  param(
    [string]$Path,
    [hashtable]$Map
  )
  $dir = Split-Path -Parent $Path
  New-Item -ItemType Directory -Path $dir -Force | Out-Null
  ($Map | ConvertTo-Json -Depth 8) | Set-Content -LiteralPath $Path -Encoding UTF8
}

function Initialize-AnchorArchiveState {
  param(
    [string]$OutputDir,
    [string]$AnchorName
  )
  $archiveDir = Get-AnchorArchiveDir -OutputDir $OutputDir -AnchorName $AnchorName
  New-Item -ItemType Directory -Path $archiveDir -Force | Out-Null
  $archiveMdPath = Join-Path $archiveDir $AnchorArchiveMdName
  $archiveDocxPath = Join-Path $archiveDir $AnchorArchiveDocxName
  $indexPath = Join-Path $archiveDir $AnchorArchiveIndexName
  if (-not (Test-Path -LiteralPath $archiveMdPath)) {
    @(
      "# $AnchorName 直播产品总档案"
      ""
      "> 这里持续汇总该主播的产品分品记录。每个产品只保留前 3 次出现的话术、清洗稿和引用式分析，后续只累计次数。"
      ""
    ) | Set-Content -LiteralPath $archiveMdPath -Encoding UTF8
    try {
      Write-MarkdownAsDocx -Markdown (Get-Content -LiteralPath $archiveMdPath -Raw -Encoding UTF8) -Path $archiveDocxPath
    } catch {
      Write-Step "Warning: failed to create anchor archive Word file: $($_.Exception.Message)"
    }
  }
  if (-not (Test-Path -LiteralPath $indexPath)) {
    Export-AnchorArchiveIndex -Path $indexPath -Map @{}
  }
  return [PSCustomObject]@{
    ArchiveDir = $archiveDir
    ArchiveMdPath = $archiveMdPath
    ArchiveDocxPath = $archiveDocxPath
    IndexPath = $indexPath
  }
}

function New-AnchorProductNotesPrompt {
  param(
    [string]$AnchorName,
    [string]$ProductName,
    [int]$Occurrence,
    [string]$RawTranscript,
    [string]$CleanTranscript
  )

  return @"
你只需要输出 Markdown，不要输出问候、解释、文件路径、代码块、小标题编号式展开，尤其不要使用“第一、第二、第三”这种套路结构。
不要调用工具，不要编辑本地文件。stdout 会直接被保存为产品笔记。

任务：把一段产品逐字稿做成“引用原文的分析笔记”。

要求：
1. 只针对第 $Occurrence 次出现的产品话术。
2. 必须尽量引用原文中的具体句子、短语、表达方式来分析。
3. 先把口水话清洗掉，再写分析。
4. 不要空泛概括，不要车轱辘话，不要自说自话。
5. 不要写成总论式报告，写成贴着原话走的笔记。
6. 输出内容可以自然分段，但不要用“1. / 2. / 3.”这类标题编号。
7. 不要输出“清洗后逐字稿”这个标题，也不要在分析笔记内部整段复述清洗稿。

基本信息：
- 主播：$AnchorName
- 产品：$ProductName
- 第几次出现：第 $Occurrence 次

请按下面顺序写：
- 直接开始写引用式分析正文
- 每一组先引用原始逐字稿中的一句或一小段话
- 引用后紧跟分析，围绕原句解释它在卖点、场景、信任、价格、催单上的作用
- 清洗后逐字稿只作为理解辅助，不作为引用来源，也不要整段输出

原文逐字稿：

$RawTranscript

清洗后逐字稿：

$CleanTranscript
"@
}

function Append-AnchorProductArchiveEntry {
  param(
    [string]$ArchiveMdPath,
    [string]$ProductName,
    [string]$DocumentName,
    [int]$Occurrence,
    [string]$RawTranscript,
    [string]$CleanTranscript,
    [string]$Notes
  )

  $existing = ""
  if (Test-Path -LiteralPath $ArchiveMdPath) {
    $existing = Get-Content -LiteralPath $ArchiveMdPath -Raw -Encoding UTF8
  }

  $section = @"

## $ProductName

- 来源直播：$DocumentName
- 第几次出现：第 $Occurrence 次

### 原文逐字稿

$RawTranscript

### 清洗后逐字稿

$CleanTranscript

### 引用式分析笔记

$Notes
"@

  Set-Content -LiteralPath $ArchiveMdPath -Value ($existing + $section).TrimStart() -Encoding UTF8
  try {
    Write-MarkdownAsDocx -Markdown (Get-Content -LiteralPath $ArchiveMdPath -Raw -Encoding UTF8) -Path (Join-Path (Split-Path -Parent $ArchiveMdPath) $AnchorArchiveDocxName)
  } catch {
    Write-Step "Warning: failed to refresh anchor archive Word file: $($_.Exception.Message)"
  }
}

function Append-AnchorProductStudyDocument {
  param(
    [string]$ArchiveMdPath,
    [string]$ProductName,
    [string]$DocumentName,
    [int]$Occurrence,
    [string]$StudyDocument
  )

  $existing = ""
  if (Test-Path -LiteralPath $ArchiveMdPath) {
    $existing = Get-Content -LiteralPath $ArchiveMdPath -Raw -Encoding UTF8
  }

  $section = @"

## $ProductName

- 来源直播：$DocumentName
- 第几次出现：第 $Occurrence 次

$StudyDocument
"@

  Set-Content -LiteralPath $ArchiveMdPath -Value ($existing + $section).TrimStart() -Encoding UTF8
  try {
    Write-MarkdownAsDocx -Markdown (Get-Content -LiteralPath $ArchiveMdPath -Raw -Encoding UTF8) -Path (Join-Path (Split-Path -Parent $ArchiveMdPath) $AnchorArchiveDocxName)
  } catch {
    Write-Step "Warning: failed to refresh anchor archive Word file: $($_.Exception.Message)"
  }
}

function Get-AnchorProductOccurrence {
  param(
    [string]$ArchiveIndexPath,
    [string]$ProductName,
    [string]$DocumentName
  )

  $index = Import-AnchorArchiveIndex -Path $ArchiveIndexPath
  $entry = $null
  if ($index.ContainsKey($ProductName)) {
    $entry = $index[$ProductName]
  } else {
    $entry = [PSCustomObject]@{
      产品名 = $ProductName
      出现次数 = 0
      首次出现直播 = ""
      最后出现直播 = ""
    }
  }

  $entry.出现次数 = [int]$entry.出现次数 + 1
  $entry.最后出现直播 = $DocumentName
  if ([string]::IsNullOrWhiteSpace($entry.首次出现直播)) {
    $entry.首次出现直播 = $DocumentName
  }

  $index[$ProductName] = $entry
  Export-AnchorArchiveIndex -Path $ArchiveIndexPath -Map $index
  return [int]$entry.出现次数
}

function Update-AnchorProductArchive {
  param(
    [string]$ArchiveIndexPath,
    [string]$ArchiveMdPath,
    [string]$DocumentName,
    [string]$AnchorName,
    [object[]]$ProductSegments,
    [string]$SkillMarkdown,
    [string]$WorkspaceRoot
  )

  $index = Import-AnchorArchiveIndex -Path $ArchiveIndexPath
  $archivePromptDir = Join-Path (Split-Path -Parent $ArchiveMdPath) $PromptDirName
  New-Item -ItemType Directory -Path $archivePromptDir -Force | Out-Null
  foreach ($segment in $ProductSegments) {
    if (-not (Test-ProductTitle $segment.Title)) { continue }
    $productName = Get-CanonicalProductName $segment.Title
    if ([string]::IsNullOrWhiteSpace($productName)) { continue }

    $entry = $null
    if ($index.ContainsKey($productName)) {
      $entry = $index[$productName]
    } else {
      $entry = [PSCustomObject]@{
        产品名 = $productName
        出现次数 = 0
        首次出现直播 = ""
        最后出现直播 = ""
      }
    }

    $entry.出现次数 = [int]$entry.出现次数 + 1
    $entry.最后出现直播 = $DocumentName
    if ([string]::IsNullOrWhiteSpace($entry.首次出现直播)) {
      $entry.首次出现直播 = $DocumentName
    }

    if ($entry.出现次数 -le 3) {
      $rawProductMd = @"
# $AnchorName - $productName 第 $($entry.出现次数) 次出现原文

- 来源直播：$DocumentName
- 原始标题：$($segment.Title)
- 段落范围：P$($segment.Start)-P$($segment.End)

## 原始逐字稿

$($segment.Text)
"@
      $safeProductPromptName = Get-SafeName $productName
      $cleanProductPrompt = New-CleanPrompt -SkillMarkdown $SkillMarkdown -DocumentName "$DocumentName-$productName-第$($entry.出现次数)次" -Transcript $rawProductMd
      $cleanProductMd = Invoke-CodexExec `
        -Prompt $cleanProductPrompt `
        -WorkingDirectory $WorkspaceRoot `
        -PromptPath (Join-Path $archivePromptDir "${safeProductPromptName}_clean_prompt.txt") `
        -StdoutPath (Join-Path $archivePromptDir "${safeProductPromptName}_clean_stdout.md") `
        -StderrPath (Join-Path $archivePromptDir "${safeProductPromptName}_clean_stderr.txt")

      $notesPrompt = New-AnchorProductNotesPrompt -AnchorName $AnchorName -ProductName $productName -Occurrence $entry.出现次数 -RawTranscript $rawProductMd -CleanTranscript $cleanProductMd
      $notes = Invoke-CodexExec `
        -Prompt $notesPrompt `
        -WorkingDirectory $WorkspaceRoot `
        -PromptPath (Join-Path $archivePromptDir "${safeProductPromptName}_notes_prompt.txt") `
        -StdoutPath (Join-Path $archivePromptDir "${safeProductPromptName}_notes_stdout.md") `
        -StderrPath (Join-Path $archivePromptDir "${safeProductPromptName}_notes_stderr.txt")

      Append-AnchorProductArchiveEntry `
        -ArchiveMdPath $ArchiveMdPath `
        -ProductName $productName `
        -DocumentName $DocumentName `
        -Occurrence $entry.出现次数 `
        -RawTranscript $rawProductMd `
        -CleanTranscript $cleanProductMd `
        -Notes $notes
    }

    $index[$productName] = $entry
  }

  Export-AnchorArchiveIndex -Path $ArchiveIndexPath -Map $index
}

function Update-ProductLedger {
  param(
    [string]$LedgerPath,
    [object[]]$ProductSegments,
    [string]$AnchorName,
    [string]$DocumentName,
    [string]$OutputDir,
    [string]$RunDate
  )

  $rows = New-Object System.Collections.Generic.List[object]
  foreach ($row in (Import-ProductLedger $LedgerPath)) {
    $rows.Add($row)
  }

  $newProducts = New-Object System.Collections.Generic.List[object]
  foreach ($segment in $ProductSegments) {
    if (-not (Test-ProductTitle $segment.Title)) { continue }
    $productName = Get-CanonicalProductName $segment.Title
    $existing = @($rows | Where-Object { $_.产品名 -eq $productName })
    if ($existing.Count -eq 0) {
      $newProducts.Add($segment)
      $rows.Add([PSCustomObject]@{
        主播 = $AnchorName
        产品名 = $productName
        首次出现日期 = $RunDate
        首次出现直播 = $DocumentName
        首次出现结果目录 = $OutputDir
        新品分析文档 = ""
        出现次数 = 1
        最近出现日期 = $RunDate
        最近出现直播 = $DocumentName
        备注 = ""
      })
    } else {
      $row = $existing[0]
      $count = 0
      [void][int]::TryParse([string]$row.出现次数, [ref]$count)
      $row.出现次数 = $count + 1
      $row.最近出现日期 = $RunDate
      $row.最近出现直播 = $DocumentName
    }
  }

  Export-ProductLedger -Path $LedgerPath -Rows $rows.ToArray()
  return @($newProducts.ToArray())
}

function Add-ZipTextEntry {
  param(
    [System.IO.Compression.ZipArchive]$Zip,
    [string]$Name,
    [string]$Content
  )
  $entry = $Zip.CreateEntry($Name)
  $stream = $entry.Open()
  try {
    $writer = New-Object System.IO.StreamWriter($stream, (New-Object System.Text.UTF8Encoding($false)))
    try {
      $writer.Write($Content)
    } finally {
      $writer.Dispose()
    }
  } finally {
    $stream.Dispose()
  }
}

function ConvertTo-WordXmlText {
  param([string]$Text)
  return [System.Security.SecurityElement]::Escape($Text)
}

function ConvertTo-WordParagraphXml {
  param([string]$Line)

  $style = ""
  $paragraphProps = ""
  $text = $Line
  if ($Line.StartsWith("# ")) {
    $style = '<w:pStyle w:val="Title"/>'
    $paragraphProps = '<w:outlineLvl w:val="0"/>'
    $text = $Line.Substring(2).Trim()
  } elseif ($Line.StartsWith("## ")) {
    $style = '<w:pStyle w:val="Heading1"/>'
    $paragraphProps = '<w:outlineLvl w:val="0"/><w:spacing w:before="360" w:after="160"/>'
    $text = $Line.Substring(3).Trim()
  } elseif ($Line.StartsWith("> ")) {
    $style = '<w:pStyle w:val="Quote"/>'
    $text = $Line.Substring(2).Trim()
  }

  $escaped = ConvertTo-WordXmlText $text
  if ([string]::IsNullOrWhiteSpace($escaped)) {
    return '<w:p/>'
  }
  return "<w:p><w:pPr>$style$paragraphProps</w:pPr><w:r><w:t xml:space=""preserve"">$escaped</w:t></w:r></w:p>"
}

function Write-MarkdownAsDocx {
  param(
    [string]$Markdown,
    [string]$Path
  )

  Add-Type -AssemblyName System.IO.Compression.FileSystem
  if (Test-Path -LiteralPath $Path) {
    Remove-Item -LiteralPath $Path -Force
  }

  $lines = @($Markdown -split "\r?\n")
  $paragraphXml = New-Object System.Collections.Generic.List[string]
  foreach ($line in $lines) {
    $paragraphXml.Add((ConvertTo-WordParagraphXml $line))
  }
  $bodyXml = $paragraphXml -join "`r`n"

  $contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
'@

  $rels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
'@

  $documentRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>
'@

  $styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:basedOn w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="Heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:outlineLvl w:val="0"/><w:spacing w:before="360" w:after="160"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Quote">
    <w:name w:val="Quote"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:i/><w:color w:val="666666"/></w:rPr>
  </w:style>
</w:styles>
'@

  $document = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
$bodyXml
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>
"@

  $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
  try {
    Add-ZipTextEntry -Zip $zip -Name "[Content_Types].xml" -Content $contentTypes
    Add-ZipTextEntry -Zip $zip -Name "_rels/.rels" -Content $rels
    Add-ZipTextEntry -Zip $zip -Name "word/_rels/document.xml.rels" -Content $documentRels
    Add-ZipTextEntry -Zip $zip -Name "word/styles.xml" -Content $styles
    Add-ZipTextEntry -Zip $zip -Name "word/document.xml" -Content $document
  } finally {
    $zip.Dispose()
  }
}

function New-CleanPrompt {
  param(
    [string]$SkillMarkdown,
    [string]$DocumentName,
    [string]$Transcript
  )

  return @"
你只需要输出一份完整的 Markdown 清洗后逐字稿，不要输出问候、解释、总结、分析报告、文件路径、代码块。
不要调用工具，不要编辑本地文件。stdout 会直接被保存为清洗结果。

下面是必须遵守的逐字稿清洗 skill 规则：

$SkillMarkdown

---

当前任务：
- 文件名：$DocumentName
- 处理方式：整篇逐字稿一次性清洗，不拆分输出

请对下面整篇逐字稿执行“一轮到位清洗”：删除无意义语气词和重复口癖，修正明显识别错误和断句错误，保留主讲人口吻，不总结，不改变原意。
如果遇到无法确定的疑似识别错误，保留原表达并标注“（疑似转录错误，需人工确认）”。

输出格式必须是 Markdown：
1. 第一行必须是 `# $DocumentName 逐字稿语义校正版`。
2. 标题下必须有一段“整理说明”，说明本文仅做不改变原意的清洗、顺句和校正。
3. 正文必须按内容自然划分 `## 一、...`、`## 二、...`、`## 三、...` 等二级大标题。
4. 二级标题要根据真实内容提炼，帮助阅读，但不能把逐字稿改成总结稿。
5. 不要输出“分段01/分段02”这类技术分段标题。

待清洗原文：

$Transcript
"@
}

function New-AnalysisPrompt {
  param(
    [string]$AnalysisPrompt,
    [string]$DocumentName,
    [string]$CleanTranscript,
    [string]$SourceCategory = ""
  )

  $meetingCategory = U "\u4f1a\u8bae\u9010\u5b57\u7a3f"
  $styleOverride = if ($SourceCategory -eq $meetingCategory) {
@"

会议复盘报告的额外规则（优先级高于上面的深度分析提示词）：

1. 不要为了做表格而做表格。全文不设表格最低数量，0 个表格也可以。
2. 默认用“小标题 + 原话引用 + 段落分析”的笔记式写法，让人读起来像老师复盘拆解，而不是数据库报表。
3. 只有当内容天然适合对比、分层、清单核对，且不用表格反而更难读时，才可以使用表格。
4. 如果使用表格，整篇尽量控制在 1-3 个以内，每个表格必须有真实信息增量。
5. 忽略原提示词中关于“表格数量最低标准”“必须逐品表格”“每多少字一个表格”的要求。
6. 会议复盘不是直播稿分析，不要输出产品上新、新品塑品学习库、主播产品档案、逐品映射表。
7. 不要强硬迁移到比比。报告重点放在老师观点、复盘判断、问题诊断、方法论、话术逻辑和底层机制的深度分析上。
8. 只有当原文内容和比比业务存在自然连接，且迁移能提供真实启发时，才写“迁移到比比”；没有自然连接就不写迁移段落。
9. 如果写迁移，篇幅要克制，作为分析后的延伸，不要喧宾夺主；不要每个分析点都安排迁移。
"@
  } else {
@"

视觉呈现规则：

不要为了做表格而做表格。只有当表格能明显提高对比、分层或清单阅读效率时才使用。
"@
  }

  return @"
你只需要输出最终 Markdown 深度分析报告，不要输出问候、解释、文件路径或代码块，也不要输出“第一、第二、第三”这种结构。
不要调用工具，不要编辑本地文件。stdout 会直接被保存为分析文档。

下面是必须严格遵守的深度分析提示词：

$AnalysisPrompt

---

当前任务：
- 文件名：$DocumentName
- 输入材料：已经清洗后的完整逐字稿
$styleOverride

请基于下面的清洗后逐字稿，按提示词要求输出一份完整、可直接阅读的深度分析报告。
分析时尽量贴着原文走，少用空话，不要写成模板化总论。

清洗后逐字稿：

$CleanTranscript
"@
}

function New-NewProductAnalysisPrompt {
  param(
    [string]$AnchorName,
    [string]$ProductName,
    [string]$DocumentName,
    [string]$RawTranscript,
    [string]$CleanTranscript
  )

  return @"
你只需要输出 Markdown，不要输出问候、解释、文件路径或代码块。
不要调用工具，不要编辑本地文件。stdout 会直接被保存为新品塑品逻辑分析文档。

任务：分析某个主播首次出现的新产品话术，沉淀为“新品塑品学习文档”。

基本信息：
- 主播：$AnchorName
- 新品：$ProductName
- 来源直播：$DocumentName

请严格按以下结构输出：

# $AnchorName - $ProductName 新品塑品逻辑分析

## 一、基本信息

- 主播：
- 新品：
- 来源直播：
- 分析说明：本分析基于该新品对应的逐字稿片段，不代表整场直播。

## 二、新品清洗后逐字稿

放入清洗后逐字稿正文。

## 三、塑品逻辑分析

这里不要写“1. 开场切入”“2. 用户痛点”“3. 信任建立”这类小标题，也不要写“第一、第二、第三”这种编号式结构。
不要单独输出“可复用话术句式”，也不要输出“原始逐字稿摘录”章节。

分析必须采用“原句引用 + 紧跟分析”的格式。每一组都先摘出一句或一小段原文，再在下面解释这句话为什么有效，分析它如何完成场景切入、痛点放大、信任建立、卖点转口语、价格机制、互动促单或情绪推动。

格式示例：

> “这里放原文中的一句话。”

这句话的分析写在这里。要贴着原句讲，不要空泛总结。可以指出它把什么生活场景讲具体了，怎么把卖点说成人话，怎么降低用户犹豫，或者怎么把价格、赠品、数量讲出紧迫感。

要求：
- 每段分析都必须对应一段原文引用。
- 引用尽量短，选最有塑品价值的句子，不要整段大段复制。
- 分析要自然连贯，不要写成模板清单。
- 可以覆盖开场切入、用户痛点、信任建立、卖点口语化、价格机制、互动促单，但不要把这些词当作小标题逐条展开。

待分析原始逐字稿：

$RawTranscript

---

待分析清洗后逐字稿：

$CleanTranscript
"@
}

function New-NewProductStudyDocument {
  param(
    [string]$AnchorName,
    [string]$ProductName,
    [string]$DocumentName,
    [string]$RawTranscript,
    [string]$CleanTranscript,
    [string]$Analysis
  )

  return @"
# $AnchorName - $ProductName 新品塑品学习文档

## 一、基本信息

- 主播：$AnchorName
- 新品：$ProductName
- 来源直播：$DocumentName
- 生成时间：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')

## 二、新品原始逐字稿

$RawTranscript

## 三、新品清洗后逐字稿

$CleanTranscript

## 四、引用式塑品逻辑分析

$Analysis
"@
}

function Find-TranscriptFiles {
  param([string]$Root)
  if (-not (Test-Path -LiteralPath $Root)) {
    New-Item -ItemType Directory -Path $Root -Force | Out-Null
  }

  if (-not [string]::IsNullOrWhiteSpace($OnlyFile)) {
    if (Test-Path -LiteralPath $OnlyFile) {
      return @(Get-Item -LiteralPath $OnlyFile)
    }
    throw "OnlyFile not found: $OnlyFile"
  }

  return @(Get-ChildItem -LiteralPath $Root -Recurse -File | Where-Object {
    $extension = $_.Extension.ToLowerInvariant()
    if ($SupportedExtensions -notcontains $extension) { return $false }
    if ($_.Name.StartsWith('~$')) { return $false }
    if ($_.Name -eq $OriginalName -or $_.Name -eq $ProductSegmentedName -or $_.Name -eq $CleanMdName -or $_.Name -eq $CleanTxtName -or $_.Name -eq $AnalysisName -or $_.Name -eq $LiveAnalysisName -or $_.Name -eq $MeetingAnalysisName -or $_.Name -eq $RunLogName) { return $false }

    $pathParts = $_.FullName -split '[\\/]'
    if ($pathParts -contains $PromptDirName) { return $false }
    if (-not ($pathParts | Where-Object { $PendingDirNames -contains $_ })) { return $false }
    return $true
  })
}

if (-not (Test-Path -LiteralPath $SkillFile)) {
  throw "Skill file not found: $SkillFile"
}

$skillMarkdown = Read-SkillMarkdown $SkillFile
$files = Find-TranscriptFiles $InputDir

Write-Step "Workspace: $WorkspaceRoot"
Write-Step "Input: $InputDir"
Write-Step "Output: $OutputRoot"
Write-Step "Skill: $SkillFile"
Write-Step "Pending folders: $($PendingDirNames -join ', ')"
Write-Step "Pending files: $($files.Count)"

$processedCount = 0
foreach ($file in $files) {
  $task = Get-TranscriptTask $file
  if ($null -eq $task) {
    Write-Step "Skip file outside pending folder: $($file.FullName)"
    continue
  }

  $documentName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
  $outputDir = $task.OutputDir
  $markerPath = Join-Path $outputDir $DoneMarkerName
  $analysisPromptFileForTask = $task.AnalysisPromptFile
  $analysisFileName = $task.AnalysisFileName
  $sourceTargetPath = Get-UniqueFilePath $task.SourceTargetPath
  $isLiveTranscript = $task.SourceCategory -eq (U "\u76f4\u64ad\u9010\u5b57\u7a3f")

  if ((Test-Path -LiteralPath $markerPath) -and -not $Force) {
    Write-Step "Skip already cleaned and analyzed: $($file.FullName)"
    continue
  }

  Write-Step "Start: $($file.FullName)"
  if (-not (Wait-FileStable $file.FullName)) {
    Write-Step "Skip unstable or missing file: $($file.FullName)"
    continue
  }

  $transcript = Read-TranscriptText $file.FullName
  if ([string]::IsNullOrWhiteSpace($transcript)) {
    Write-Step "Skip empty transcript: $($file.FullName)"
    continue
  }
  $paragraphs = Split-TranscriptParagraphs $transcript

  if ($DryRun) {
    $flow = if ($isLiveTranscript) { "product split by original paragraphs then clean and analyze" } else { "clean original transcript then analyze with course prompt" }
    Write-Step "DryRun: $($file.Name) -> output=$outputDir, sourceTarget=$sourceTargetPath, prompt=$analysisPromptFileForTask, chars=$($transcript.Length), paragraphs=$($paragraphs.Count), flow=$flow"
    continue
  }

  if (-not (Test-Path -LiteralPath $analysisPromptFileForTask)) {
    throw "Analysis prompt file not found: $analysisPromptFileForTask"
  }
  $analysisPrompt = Get-Content -LiteralPath $analysisPromptFileForTask -Raw -Encoding UTF8

  New-Item -ItemType Directory -Path $outputDir -Force | Out-Null
  $promptDir = Join-Path $outputDir $PromptDirName
  New-Item -ItemType Directory -Path $promptDir -Force | Out-Null

  Set-Content -LiteralPath (Join-Path $outputDir $OriginalName) -Value $transcript -Encoding UTF8

  $cleanInput = $transcript
  $productSegmentedDocxPath = ""
  $ledgerPath = ""
  $archivePath = ""
  $newProductSegments = @()

  if ($isLiveTranscript) {
    Write-Step "Split transcript by product"
    $productSplitPrompt = New-ProductSplitPrompt `
      -DocumentName $documentName `
      -Paragraphs $paragraphs
    $productSplitJson = Invoke-CodexExec `
      -Prompt $productSplitPrompt `
      -WorkingDirectory $WorkspaceRoot `
      -PromptPath (Join-Path $promptDir "product_split_prompt.txt") `
      -StdoutPath (Join-Path $promptDir "product_split_stdout.json") `
      -StderrPath (Join-Path $promptDir "product_split_stderr.txt")
    $productSplitPlan = ConvertFrom-JsonObject $productSplitJson
    Set-Content -LiteralPath (Join-Path $outputDir $ProductSplitPlanName) -Value ($productSplitPlan | ConvertTo-Json -Depth 6) -Encoding UTF8
    $productSegmented = ConvertTo-ProductSegmentedTranscript `
      -DocumentName $documentName `
      -Paragraphs $paragraphs `
      -Plan $productSplitPlan
    Set-Content -LiteralPath (Join-Path $outputDir $ProductSegmentedName) -Value $productSegmented -Encoding UTF8
    $cleanInput = $productSegmented
    $productSegmentedDocxPath = Join-Path $outputDir $ProductSegmentedDocxName
    try {
      Write-MarkdownAsDocx -Markdown $productSegmented -Path $productSegmentedDocxPath
    } catch {
      Write-Step "Warning: failed to create product-segmented Word file: $($_.Exception.Message)"
      $productSegmentedDocxPath = ""
    }

    $anchorName = Split-Path -Leaf (Split-Path -Parent $outputDir)
    $runDate = Get-Date -Format "yyyy-MM-dd"
    $productSegments = @(Get-ProductSegments -Paragraphs $paragraphs -Plan $productSplitPlan)
    $uniqueProductSegments = @(Get-UniqueProductSegments -ProductSegments $productSegments)
    $ledgerPath = Get-AnchoreLedgerPath -OutputDir $outputDir
    $archiveState = Initialize-AnchorArchiveState -OutputDir $outputDir -AnchorName $anchorName
    $archivePath = $archiveState.ArchiveMdPath
    $newProductSegments = @(Update-ProductLedger `
      -LedgerPath $ledgerPath `
      -ProductSegments $uniqueProductSegments `
      -AnchorName $anchorName `
      -DocumentName $documentName `
      -OutputDir $outputDir `
      -RunDate $runDate)

    if ($newProductSegments.Count -gt 0) {
      Write-Step "New products detected: $($newProductSegments.Count)"
    }

    foreach ($newProduct in $newProductSegments) {
      $productName = Get-CanonicalProductName $newProduct.Title
      $productOccurrence = Get-AnchorProductOccurrence `
        -ArchiveIndexPath $archiveState.IndexPath `
        -ProductName $productName `
        -DocumentName $documentName
      $safeProductName = Get-SafeName $productName
      $newProductDir = Join-PathParts -Root (Join-Path (Split-Path -Parent $outputDir) $NewProductLibraryDirName) -Parts @($safeProductName)
      New-Item -ItemType Directory -Path $newProductDir -Force | Out-Null
      $newProductPromptDir = Join-Path $newProductDir $PromptDirName
      New-Item -ItemType Directory -Path $newProductPromptDir -Force | Out-Null

      $rawNewProductMd = @"
# $anchorName - $productName 新品原始逐字稿

- 来源直播：$documentName
- 原始标题：$($newProduct.Title)
- 段落范围：P$($newProduct.Start)-P$($newProduct.End)

## 原始逐字稿

$($newProduct.Text)
"@
      Set-Content -LiteralPath (Join-Path $newProductDir $NewProductRawName) -Value $rawNewProductMd -Encoding UTF8

      Write-Step "Clean new product transcript: $productName"
      $newProductCleanPrompt = New-CleanPrompt `
        -SkillMarkdown $skillMarkdown `
        -DocumentName "$documentName-$productName" `
        -Transcript $rawNewProductMd
      $newProductCleaned = Invoke-CodexExec `
        -Prompt $newProductCleanPrompt `
        -WorkingDirectory $WorkspaceRoot `
        -PromptPath (Join-Path $newProductPromptDir "new_product_clean_prompt.txt") `
        -StdoutPath (Join-Path $newProductPromptDir "new_product_clean_stdout.md") `
        -StderrPath (Join-Path $newProductPromptDir "new_product_clean_stderr.txt")
      Set-Content -LiteralPath (Join-Path $newProductDir $NewProductCleanName) -Value $newProductCleaned -Encoding UTF8

      Write-Step "Analyze new product framing: $productName"
      $newProductAnalysisPrompt = New-NewProductAnalysisPrompt `
        -AnchorName $anchorName `
        -ProductName $productName `
        -DocumentName $documentName `
        -RawTranscript $rawNewProductMd `
        -CleanTranscript $newProductCleaned
      $newProductAnalysis = Invoke-CodexExec `
        -Prompt $newProductAnalysisPrompt `
        -WorkingDirectory $WorkspaceRoot `
        -PromptPath (Join-Path $newProductPromptDir "new_product_analysis_prompt.txt") `
        -StdoutPath (Join-Path $newProductPromptDir "new_product_analysis_stdout.md") `
        -StderrPath (Join-Path $newProductPromptDir "new_product_analysis_stderr.txt")
      Set-Content -LiteralPath (Join-Path $newProductDir $NewProductAnalysisName) -Value $newProductAnalysis -Encoding UTF8

      $newProductStudyDoc = New-NewProductStudyDocument `
        -AnchorName $anchorName `
        -ProductName $productName `
        -DocumentName $documentName `
        -RawTranscript $rawNewProductMd `
        -CleanTranscript $newProductCleaned `
        -Analysis $newProductAnalysis
      $studyMdPath = Join-Path $newProductDir (U "\u65b0\u54c1\u5851\u54c1\u5b66\u4e60\u6587\u6863.md")
      Set-Content -LiteralPath $studyMdPath -Value $newProductStudyDoc -Encoding UTF8
      $studyDocxPath = Join-Path $newProductDir $NewProductDocxName
      try {
        Write-MarkdownAsDocx -Markdown $newProductStudyDoc -Path $studyDocxPath
      } catch {
        Write-Step "Warning: failed to create new product Word file: $($_.Exception.Message)"
      }
      Set-ProductLedgerAnalysisPath -LedgerPath $ledgerPath -ProductName $productName -AnalysisPath $studyMdPath

      if ($productOccurrence -le 3) {
        Append-AnchorProductStudyDocument `
          -ArchiveMdPath $archiveState.ArchiveMdPath `
          -ProductName $productName `
          -DocumentName $documentName `
          -Occurrence $productOccurrence `
          -StudyDocument $newProductStudyDoc
      }
    }
  }

  Write-Step "Clean transcript"
  $cleanPrompt = New-CleanPrompt `
    -SkillMarkdown $skillMarkdown `
    -DocumentName $documentName `
    -Transcript $cleanInput
  $cleaned = Invoke-CodexExec `
    -Prompt $cleanPrompt `
    -WorkingDirectory $WorkspaceRoot `
    -PromptPath (Join-Path $promptDir "clean_prompt.txt") `
    -StdoutPath (Join-Path $promptDir "clean_stdout.md") `
    -StderrPath (Join-Path $promptDir "clean_stderr.txt")

  Set-Content -LiteralPath (Join-Path $outputDir $CleanMdName) -Value $cleaned -Encoding UTF8
  Set-Content -LiteralPath (Join-Path $outputDir $CleanTxtName) -Value ($cleaned -replace "`r?`n", "`r`n") -Encoding UTF8

  Write-Step "Analyze cleaned transcript"
  $analysisTaskPrompt = New-AnalysisPrompt `
    -AnalysisPrompt $analysisPrompt `
    -DocumentName $documentName `
    -CleanTranscript $cleaned `
    -SourceCategory $task.SourceCategory
  $analysis = Invoke-CodexExec `
    -Prompt $analysisTaskPrompt `
    -WorkingDirectory $WorkspaceRoot `
    -PromptPath (Join-Path $promptDir "analysis_prompt.txt") `
    -StdoutPath (Join-Path $promptDir "analysis_stdout.md") `
    -StderrPath (Join-Path $promptDir "analysis_stderr.txt")

  Set-Content -LiteralPath (Join-Path $outputDir $analysisFileName) -Value $analysis -Encoding UTF8

  $sourceTargetDir = [System.IO.Path]::GetDirectoryName($sourceTargetPath)
  New-Item -ItemType Directory -Path $sourceTargetDir -Force | Out-Null
  Move-Item -LiteralPath $file.FullName -Destination $sourceTargetPath

  $log = @(
    "# 运行记录"
    ""
    "- 完成时间：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    "- 源文件：$($file.FullName)"
    "- 源文件归位：$sourceTargetPath"
    "- 输出目录：$outputDir"
    "- 原文字数：$($transcript.Length)"
    "- 原文段落数：$($paragraphs.Count)"
    "- 分品与产品上新：$(if ($isLiveTranscript) { '已执行直播分品与产品沉淀' } else { '未执行；非直播逐字稿' })"
    "- 分品稿：$(if ($isLiveTranscript) { Join-Path $outputDir $ProductSegmentedName } else { '无' })"
    "- 分品稿Word版：$(if (-not $isLiveTranscript) { '无' } elseif ([string]::IsNullOrWhiteSpace($productSegmentedDocxPath)) { '生成失败或未生成' } else { $productSegmentedDocxPath })"
    "- 主播产品上新记录表：$(if ($isLiveTranscript) { $ledgerPath } else { '无' })"
    "- 主播产品总档案：$(if ($isLiveTranscript) { $archivePath } else { '无' })"
    "- 本场识别新品数：$(if ($isLiveTranscript) { $newProductSegments.Count } else { 0 })"
    "- 清洗稿字数：$($cleaned.Length)"
    "- 清洗规则：$SkillFile"
    "- 分析提示词：$analysisPromptFileForTask"
    "- 处理方式：整篇清洗 + 整篇分析，不输出分段分析稿"
  ) -join "`r`n"
  Set-Content -LiteralPath (Join-Path $outputDir $RunLogName) -Value $log -Encoding UTF8

  $marker = [ordered]@{
    source = $file.FullName
    relocatedSource = $sourceTargetPath
    output = $outputDir
    completedAt = (Get-Date).ToString("s")
    sourceLastWriteTime = $file.LastWriteTime.ToString("s")
    sourceLength = $file.Length
    transcriptChars = $transcript.Length
    transcriptParagraphs = $paragraphs.Count
    cleanedChars = $cleaned.Length
    sourceCategory = $task.SourceCategory
    analysisPromptFile = $analysisPromptFileForTask
  } | ConvertTo-Json -Depth 4
  Set-Content -LiteralPath $markerPath -Value $marker -Encoding UTF8

  $processedCount += 1
  Write-Step "Done: $($file.Name)"
}

Write-Step "All done. Successfully processed $processedCount file(s)."


