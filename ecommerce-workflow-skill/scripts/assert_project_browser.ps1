# 连接前只读核验项目专用浏览器，失败时不接管下载或页面。
param([Parameter(Mandatory=$true)][string]$ConfigPath,
      [Parameter(Mandatory=$true)][string]$Endpoint)
$ErrorActionPreference = 'Stop'
try {
  . (Join-Path $PSScriptRoot 'browser_runtime.ps1')
  $settings = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
  $address = [uri]$Endpoint
  if ($address.Scheme -notin @('http', 'ws') -or $address.Host -notin @('localhost', '127.0.0.1') -or
      $address.UserInfo -or $address.Query -or $address.Fragment -or $address.Port -ne [int]$settings.port -or
      -not $settings.profile_dir -or -not $settings.browser_path) { throw '配置与端点不匹配' }
  if ($address.Scheme -eq 'http' -and $address.AbsolutePath -ne '/') { throw '端点路径无效' }
  if (-not (Test-ProjectDevToolsEndpoint -DebugPort $address.Port -ProfileDir $settings.profile_dir -BrowserPath $settings.browser_path)) {
    throw '监听进程身份不匹配'
  }
  if ($address.Scheme -eq 'ws') {
    $version = Invoke-RestMethod -Uri "http://127.0.0.1:$($address.Port)/json/version" -TimeoutSec 2
    $actual = [uri]$version.webSocketDebuggerUrl
    if ($actual.Scheme -ne 'ws' -or $actual.Host -notin @('localhost', '127.0.0.1') -or
        $actual.Port -ne $address.Port -or $actual.AbsolutePath -ne $address.AbsolutePath) { throw '浏览器会话不匹配' }
  }
  exit 0
} catch {
  # 不输出进程命令行、用户目录或可能包含敏感信息的异常内容。
  [Console]::Error.WriteLine('项目浏览器身份核验失败')
  exit 1
}
