param(
  [string]$OutputDir = '',
  [switch]$AsJson
)
$ErrorActionPreference = 'Stop'
$SkillDir = Split-Path -Parent $PSScriptRoot
$sourceTemplate = Join-Path $SkillDir 'assets\产品调研模板.xlsx'
if (-not (Test-Path -LiteralPath $sourceTemplate -PathType Leaf)) {
  throw '仓库缺少assets/产品调研模板.xlsx，请完整下载或解压项目后重试。'
}
if (-not $OutputDir) {
  $desktopDir = [Environment]::GetFolderPath('DesktopDirectory')
  if ($desktopDir) {
    $OutputDir = Join-Path $desktopDir '亚马逊产品调研模板'
  } else {
    $OutputDir = Join-Path (Split-Path -Parent $SkillDir) '填写模板'
  }
}
$OutputDir = [System.IO.Path]::GetFullPath($OutputDir)
$templatePath = Join-Path $OutputDir '产品调研-待填写.xlsx'
[System.IO.Directory]::CreateDirectory($OutputDir) | Out-Null
$status = 'existing'
if (-not [System.IO.File]::Exists($templatePath)) {
  try {
    # 禁止覆盖，原样复制母版，不使用Excel库重存或清空用户填写内容。
    [System.IO.File]::Copy($sourceTemplate, $templatePath, $false)
    $status = 'created'
  } catch [System.IO.IOException] {
    # 同时领取时若另一个进程已创建副本，直接保留它。
    if (-not [System.IO.File]::Exists($templatePath)) { throw }
  }
}
$stateDir = Join-Path $SkillDir '.workflow-state'
[System.IO.Directory]::CreateDirectory($stateDir) | Out-Null
$hashAlgorithm = [System.Security.Cryptography.SHA256]::Create()
try {
  # 使用系统.NET计算指纹，领取模板不依赖额外模块或命令搜索路径。
  $sourceSha256 = ([BitConverter]::ToString($hashAlgorithm.ComputeHash([System.IO.File]::ReadAllBytes($sourceTemplate)))).Replace('-', '').ToLowerInvariant()
} finally { $hashAlgorithm.Dispose() }
$result = [ordered]@{
  status = $status
  template_path = $templatePath
  source_template = 'assets/产品调研模板.xlsx'
  source_sha256 = $sourceSha256
  instructions = @(
    '市场调研页A3：将示例ASIN替换为关键词反查目标，多个用英文/分隔。',
    '竞品分析页A1：将示例ASIN替换为要对比的竞品，多个用英文/分隔。',
    '数据源页：保留第1行表头，替换第2行起的示例商品及对应图片，填入自己的商品数据。'
  )
}
$result | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $stateDir 'first-use-template.json') -Encoding UTF8
if ($AsJson) {
  # 机器读取模式统一UTF-8，只输出结构化结果，不混入安装或业务完成提示。
  [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
  $result | ConvertTo-Json -Depth 4
} else {
  if ($status -eq 'created') {
    Write-Host '[模板] 已生成可填写的工作副本：'
  } else {
    Write-Host '[模板] 已有填写副本，保留现有内容：'
  }
  Write-Output $templatePath
  foreach ($instruction in $result.instructions) { Write-Host ('  '+$instruction) }
  Write-Host '[说明] 填好后把这个副本交给AI继续分析；模板母版保持不变。'
}
