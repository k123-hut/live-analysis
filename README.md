# Live Analysis

直播逐字稿分品、清洗、深度分析和主播产品档案归档工具。

## Contents

```text
scripts/
  Clean-And-Analyze-TranscriptDropBox.ps1
  Watch-CleanAndAnalyzeDropBox.ps1
skill/
  transcript-cleaning.skill
```

## What It Does

`Clean-And-Analyze-TranscriptDropBox.ps1` scans transcript files in pending folders, then:

- splits live transcripts by product segment;
- writes a product-segmented Markdown and Word document;
- cleans the transcript into a semantic corrected version;
- runs deep analysis with the matching prompt file;
- maintains product ledgers per anchor;
- creates new-product learning documents;
- appends new-product learning documents into the anchor product archive;
- moves processed source files out of pending folders.

Recognized pending folder names:

```text
待分析
01待分析
03_待AI分析
04_待AI分析
```

Supported input file types:

```text
.doc
.docx
.txt
.md
```

## Standard Workspace Layout

The script expects this workspace layout:

```text
比比知识库/
  02_AI分析输入库/
    直播逐字稿/
    课程逐字稿/
    会议逐字稿/
  03_AI分析结果库/
  07_提示词与模板/
    提示词/
  08_工具与自动化/
    逐字稿清洗.skill
```

## Run Commands

Scan and analyze only pending files under live transcripts:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File 'E:\比比知识库\08_工具与自动化\逐字稿自动清洗\Clean-And-Analyze-TranscriptDropBox.ps1' -WorkspaceRoot 'E:\比比知识库' -InputDir 'E:\比比知识库\02_AI分析输入库\直播逐字稿'
```

Dry run, without calling Codex or moving files:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File 'E:\比比知识库\08_工具与自动化\逐字稿自动清洗\Clean-And-Analyze-TranscriptDropBox.ps1' -WorkspaceRoot 'E:\比比知识库' -InputDir 'E:\比比知识库\02_AI分析输入库\直播逐字稿' -DryRun
```

Analyze one specific file:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File 'E:\比比知识库\08_工具与自动化\逐字稿自动清洗\Clean-And-Analyze-TranscriptDropBox.ps1' -WorkspaceRoot 'E:\比比知识库' -OnlyFile 'E:\比比知识库\02_AI分析输入库\直播逐字稿\01待分析\主播名\文件名.docx'
```

Start watcher:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File 'E:\比比知识库\08_工具与自动化\逐字稿自动清洗\Watch-CleanAndAnalyzeDropBox.ps1' -WorkspaceRoot 'E:\比比知识库'
```

## Output

Live transcript results are written to:

```text
03_AI分析结果库/主播直播稿分析/[主播名]/[直播文件名]/
```

Each processed live file can produce:

```text
逐字稿原文.txt
分品后逐字稿.md
分品后逐字稿.docx
_product_split_plan.json
逐字稿语义校正版.md
逐字稿语义校正版.txt
直播稿_深度分析.md
运行记录.md
```

Per anchor, the tool also maintains:

```text
产品上新记录表.csv
新品塑品学习库/
主播产品总档案/
```

## Notes

- Same-product return segments such as `秋月梨（返场）` are normalized to `秋月梨`.
- Within one live session, the same product counts once.
- Product occurrence count is based on live-session occurrence, not segment count.
- Anchor product archive reuses the new-product learning document instead of generating a second analysis.

