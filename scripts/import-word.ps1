param([string]$Source)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=New-Object System.Text.UTF8Encoding($false)
$root=Split-Path -Parent $PSScriptRoot
try {
 if(-not $Source){
  Add-Type -AssemblyName System.Windows.Forms
  $dialog=New-Object System.Windows.Forms.OpenFileDialog
  $dialog.Title='选择要审核的 Word 文件（只复制，不修改原件）'
  $dialog.Filter='Word 文件 (*.docx)|*.docx'
  $dialog.Multiselect=$false
  try {if($dialog.ShowDialog() -ne 'OK'){exit 0};$Source=$dialog.FileName} finally {$dialog.Dispose()}
 }
 $original=Get-Item -LiteralPath $Source
 if($original.PSIsContainer -or $original.Extension -ine '.docx'){throw '请选择实际的 .docx 文件。'}
 Add-Type -AssemblyName System.IO.Compression.FileSystem
 $archive=[IO.Compression.ZipFile]::OpenRead($original.FullName)
 try {if(-not $archive.GetEntry('word/document.xml')){throw '文件不是有效的 Word DOCX。'}} finally {$archive.Dispose()}
 $folder=Join-Path $root 'workspace/input'
 New-Item -ItemType Directory -Force -Path $folder | Out-Null
 # ASCII name avoids manually typing punctuation, Unicode and long paths.
 $filename='review-'+[Guid]::NewGuid().ToString('N')+'.docx'
 $destination=Join-Path $folder $filename
 Copy-Item -LiteralPath $original.FullName -Destination $destination
 if((Get-FileHash -LiteralPath $original.FullName).Hash -ne (Get-FileHash -LiteralPath $destination).Hash){throw '复制校验失败，请重新导入。'}
 Write-Host "原文件：$($original.FullName)"
 Write-Host "已复制并校验：$destination"
 Write-Host '启动 03_START_DSH.cmd，在 CDMO 自主审核新会话中粘贴下面这段：'
 Write-Output "审核 workspace/input/$filename 的报告内部一致性。优先完成可确定对应关系的数值检查，依据不足时标记需人工确认。最后导出问题单与实际覆盖范围。"
 Write-Host '如导入的是方案，请将该路径作为方案路径附在报告审核要求中。'
} catch {Write-Error $_;exit 1}
