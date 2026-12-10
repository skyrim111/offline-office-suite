$ErrorActionPreference = 'Stop'
# =============================================================================
#  离线办公系统 · 排版引擎助手（按需手动启动）
#  作用：把页面里生成的 VBA 宏注入 Word / WPS 并运行，完成"按真实排版删页"。
#  安全：只监听 127.0.0.1；不接收任何本机路径，只接收上传的文件内容；
#        只在自身临时目录内读写；不外联；空闲 30 分钟自动退出。
#  用法：双击 排版引擎助手.bat，或 powershell -File 排版引擎助手.ps1
# =============================================================================
$Port = 47628
$Prefix = "http://127.0.0.1:$Port/"
$IdleMinutes = 30

function New-JsonText {
  param([string]$s)
  if ($null -eq $s) { return '""' }
  $s = $s -replace '\\', '\\'
  $s = $s -replace '"', '\"'
  $s = $s -replace "`r", '\r'
  $s = $s -replace "`n", '\n'
  $s = $s -replace "`t", '\t'
  return '"' + $s + '"'
}

function Write-Response {
  param($ctx, [int]$code, [string]$json)
  $bytes = [Text.Encoding]::UTF8.GetBytes($json)
  $ctx.Response.StatusCode = $code
  $ctx.Response.ContentType = 'application/json; charset=utf-8'
  $ctx.Response.ContentLength64 = $bytes.Length
  $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
  $ctx.Response.OutputStream.Close()
}

function Get-Engine {
  foreach ($id in @('Word.Application', 'KWps.Application', 'WPS.Application')) {
    try {
      $app = New-Object -ComObject $id
      $ver = ''
      try { $ver = [string]$app.Version } catch { $ver = '' }
      $name = if ($id -eq 'Word.Application') { 'Word' } else { 'WPS' }
      return @{ App = $app; Name = $name; Version = $ver; ProgId = $id }
    } catch { }
  }
  return $null
}

function Get-WordVersionFast {
  $base = 'HKCU:\Software\Microsoft\Office'
  if (-not (Test-Path $base)) { return '' }
  $vers = @()
  foreach ($k in (Get-ChildItem $base -ErrorAction SilentlyContinue)) {
    if ($k.PSChildName -match '^\d+\.\d+$') { $vers += $k.PSChildName }
  }
  if ($vers.Count -eq 0) { return '' }
  $best = $vers | Sort-Object { [version]$_ } -Descending
  return [string]$best[0]
}

function Get-WordSecurityKey {
  $ver = Get-WordVersionFast
  if ($ver -eq '') {
    try {
      $p = New-Object -ComObject Word.Application
      try { $ver = [string]$p.Version } catch { $ver = '' }
      $p.Quit()
      [void][Runtime.InteropServices.Marshal]::ReleaseComObject($p)
    } catch { return $null }
  }
  if ($ver -eq '') { return $null }
  return "HKCU:\Software\Microsoft\Office\$ver\Word\Security"
}

function Wait-WordExit {
  for ($i = 0; $i -lt 25; $i++) {
    Start-Sleep -Milliseconds 300
    if (-not (Get-Process WINWORD -ErrorAction SilentlyContinue)) { return $true }
  }
  return $false
}

function Set-VbaTrust {
  param([bool]$On)
  # Word 退出时会把启动时读到的 AccessVBOM 写回注册表，所以改注册表前先让空闲实例退出
  [void](Close-IdleWord)
  $state = Join-Path $env:TEMP 'oss_vbatrust_state.txt'
  $key = Get-WordSecurityKey
  if ($null -eq $key) {
    return '{"ok":false,"error":"no_word","message":"only Microsoft Word is supported for this switch"}'
  }
  if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
  $wordRunning = [bool](Get-Process WINWORD -ErrorAction SilentlyContinue)
  $wr = 'false'; if ($wordRunning) { $wr = 'true' }
  if ($On) {
    $old = 'MISSING'
    $prop = Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue
    if ($null -ne $prop) { $old = [string]$prop.AccessVBOM }
    Set-Content -Path $state -Value ($old + '|' + $key) -Encoding ASCII
    New-ItemProperty -Path $key -Name AccessVBOM -Value 1 -PropertyType DWord -Force | Out-Null
    return '{"ok":true,"state":"on","previous":' + (New-JsonText $old) + ',"wordRunning":' + $wr + '}'
  } else {
    if (-not (Test-Path $state)) { return '{"ok":true,"state":"nothing_to_restore","wordRunning":' + $wr + '}' }
    $raw = ([IO.File]::ReadAllText($state)).Trim()
    $parts = $raw -split '\|'
    $old = $parts[0]
    $k = $parts[1]
    if ($old -eq 'MISSING') {
      Remove-ItemProperty -Path $k -Name AccessVBOM -ErrorAction SilentlyContinue
    } else {
      New-ItemProperty -Path $k -Name AccessVBOM -Value ([int]$old) -PropertyType DWord -Force | Out-Null
    }
    Remove-Item $state -Force -ErrorAction SilentlyContinue
    $now = Get-VbaTrustState
    return '{"ok":true,"state":"restored","restoredTo":' + (New-JsonText $old) + ',"now":' + (New-JsonText $now) + ',"wordRunning":' + $wr + '}'
  }
}

function Get-VbaTrustState {
  $key = Get-WordSecurityKey
  if ($null -eq $key) { return 'unknown' }
  $prop = Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue
  if ($null -eq $prop) { return 'off' }
  if ([int]$prop.AccessVBOM -eq 1) { return 'on' }
  return 'off'
}

function Close-IdleWord {
  # 若已有 Word 实例但没有打开任何文档且不可见，则安全退出，让注册表设置重新生效
  try {
    $procs = Get-Process WINWORD -ErrorAction SilentlyContinue
    if (-not $procs) { return $true }
    $app = $null
    try { $app = New-Object -ComObject Word.Application } catch { return $true }
    $idle = $false
    try { $idle = ($app.Documents.Count -eq 0 -and -not $app.Visible) } catch { $idle = $false }
    if (-not $idle) {
      try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
      return $false
    }
    try { $app.Quit() } catch { }
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
    for ($i = 0; $i -lt 20; $i++) {
      Start-Sleep -Milliseconds 300
      if (-not (Get-Process WINWORD -ErrorAction SilentlyContinue)) { break }
    }
    return $true
  } catch { return $true }
}

function Get-RunnerCode {
  return @'
Public Sub OSS_Run()
  Dim d As Object, fso As Object, ts As Object
  Dim sSrc As String, sOut As String, sMode As String, sSpec As String, sRes As String
  On Error GoTo Bad
  Set d = ThisDocument
  sSrc = d.Variables("OSS_SRC").Value
  sOut = d.Variables("OSS_OUT").Value
  sMode = d.Variables("OSS_MODE").Value
  sSpec = d.Variables("OSS_SPEC").Value
  sRes = d.Variables("OSS_RES").Value
  Call OSS_DeletePages(sSrc, sOut, sMode, sSpec, sRes)
  Exit Sub
Bad:
  On Error Resume Next
  Set fso = CreateObject("Scripting.FileSystemObject")
  Set ts = fso.CreateTextFile(Environ("TEMP") & "\oss_dp_last_error.txt", True, True)
  ts.WriteLine "ERR=" & Err.Number & " " & Err.Description
  ts.Close
End Sub
'@
}

function Invoke-DocPages {
  param([string]$Body)
  $lines = $Body -split "`n"
  $kv = @{}
  foreach ($ln in $lines) {
    $ln = $ln.Trim()
    if ($ln -eq '' -or $ln -eq 'OSS1') { continue }
    $i = $ln.IndexOf('=')
    if ($i -lt 1) { continue }
    $kv[$ln.Substring(0, $i)] = $ln.Substring($i + 1)
  }
  $code = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($kv['CODE']))
  $name = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($kv['NAME']))
  $mode = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($kv['MODE']))
  $spec = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($kv['SPEC']))
  $fileB64 = $kv['FILE']

  $tmp = Join-Path $env:TEMP ('oss_dp_' + [Guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  $ext = [IO.Path]::GetExtension($name)
  if (-not $ext) { $ext = '.docx' }
  $src = Join-Path $tmp ('src' + $ext)
  [IO.File]::WriteAllBytes($src, [Convert]::FromBase64String($fileB64))
  $out = Join-Path $tmp 'out.docx'
  $res = Join-Path $tmp 'result.txt'

  [void](Close-IdleWord)

  $eng = Get-Engine
  if ($null -eq $eng) {
    return '{"ok":false,"error":"no_engine","message":"未检测到 Word 或 WPS"}'
  }
  $app = $eng.App
  $app.Visible = $false
  $app.DisplayAlerts = 0
  try { $app.AutomationSecurity = 1 } catch { }
  $fallback = Join-Path $env:TEMP 'oss_dp_last_error.txt'
  try { Remove-Item $fallback -Force -ErrorAction SilentlyContinue } catch { }
  $hostDoc = $null
  $errCode = ''
  $errMsg = ''
  try {
    $hostDoc = $app.Documents.Add()
    try {
      [void]$hostDoc.Variables.Add('OSS_SRC', $src)
      [void]$hostDoc.Variables.Add('OSS_OUT', $out)
      [void]$hostDoc.Variables.Add('OSS_MODE', $mode)
      [void]$hostDoc.Variables.Add('OSS_SPEC', $spec)
      [void]$hostDoc.Variables.Add('OSS_RES', $res)
    } catch { }
    $vbp = $null
    try { $vbp = $hostDoc.VBProject } catch { $vbp = $null }
    if ($null -eq $vbp) {
      if ((Get-VbaTrustState) -eq 'on') {
        $errCode = 'word_stale'
        $errMsg = 'Word 正在运行且未重新加载信任设置：请先关闭所有 Word 窗口后再点一次「一键注入并运行」'
      } else {
        $errCode = 'no_vba_trust'
        if ($eng.Name -eq 'WPS') {
          $errMsg = 'WPS 未开启「信任对 VBA 工程对象模型的访问」：请在 WPS「工具 → 选项 → 宏安全性」中开启，然后关闭并重开 WPS 再试；也可以改用页面生成的脚本，复制到 WPS 的宏编辑器里运行（不需要该设置）'
        } else {
          $errMsg = 'Word 未开启「信任对 VBA 工程对象模型的访问」：可勾选页面上的「注入时临时开启信任」后重试，或在 Word「文件 → 选项 → 信任中心 → 宏设置」里手动勾选（需重启 Word 才生效）'
        }
      }
      throw $errMsg
    }
    $comp = $vbp.VBComponents.Add(1)
    $comp.CodeModule.AddFromString($code)
    $comp2 = $vbp.VBComponents.Add(1)
    $comp2.CodeModule.AddFromString((Get-RunnerCode))
    $macro = 'OSS_Run'
    $ran = $false
    try {
      $app.Run($macro)
      $ran = $true
    } catch {
      try {
        $app.Run(($hostDoc.Name + '!' + $macro))
        $ran = $true
      } catch {
        $errCode = 'run_failed'
        $errMsg = $_.Exception.Message
      }
    }
    if (-not $ran) { throw $errMsg }
  } catch {
    if ($errCode -eq '') { $errCode = 'error'; $errMsg = $_.Exception.Message }
  } finally {
    try { if ($hostDoc -ne $null) { $hostDoc.Close(0) } } catch { }
    try { $app.Quit() } catch { }
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
    [void](Wait-WordExit)
  }

  if (-not (Test-Path $res) -and (Test-Path $fallback)) {
    $errCode = 'run_failed'
    $errMsg = ([IO.File]::ReadAllText($fallback, [Text.Encoding]::Unicode)).Trim()
  }
  try { Remove-Item $fallback -Force -ErrorAction SilentlyContinue } catch { }

  $resultText = ''
  if (Test-Path $res) {
    $resultText = [IO.File]::ReadAllText($res, [Text.Encoding]::Unicode)
  }
  $outB64 = ''
  $outSize = 0
  if (Test-Path $out) {
    $outSize = (Get-Item $out).Length
    $outB64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($out))
  }

  $json = '{"ok":true,' +
          '"engine":' + (New-JsonText ($eng.Name + ' ' + $eng.Version)) + ',' +
          '"trust":' + (New-JsonText (Get-VbaTrustState)) + ',' +
          '"error":' + (New-JsonText $errCode) + ',' +
          '"message":' + (New-JsonText $errMsg) + ',' +
          '"result":' + (New-JsonText $resultText) + ',' +
          '"outSize":' + $outSize + ',' +
          '"outB64":' + (New-JsonText $outB64) + '}'

  try { Remove-Item $tmp -Recurse -Force } catch { }
  return $json
}

$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($Prefix)
try {
  $listener.Start()
} catch {
  Write-Host ("无法监听 " + $Prefix + "，可能助手已在运行或端口被占用。")
  exit 1
}
Write-Host '====================================================='
Write-Host ('  排版引擎助手已启动（仅本机 127.0.0.1:' + $Port + '）')
Write-Host '  回到页面点击「检测助手 / 一键注入并运行」即可'
Write-Host ('  空闲 ' + $IdleMinutes + ' 分钟自动退出，或直接关闭本窗口')
Write-Host '====================================================='

$deadline = (Get-Date).AddMinutes($IdleMinutes)
while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  $deadline = (Get-Date).AddMinutes($IdleMinutes)
  $origin = $ctx.Request.Headers['Origin']
  $client = $ctx.Request.Headers['X-OSS-Client']
  $path = $ctx.Request.Url.AbsolutePath

  $ctx.Response.Headers.Add('Access-Control-Allow-Origin', 'null')
  $ctx.Response.Headers.Add('Access-Control-Allow-Headers', 'X-OSS-Client, Content-Type')
  $ctx.Response.Headers.Add('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
  $ctx.Response.Headers.Add('Cache-Control', 'no-store')

  if ($ctx.Request.HttpMethod -eq 'OPTIONS') {
    $ctx.Response.StatusCode = 204
    $ctx.Response.OutputStream.Close()
    continue
  }
  if ($origin -and $origin -ne 'null') {
    Write-Response $ctx 403 '{"ok":false,"error":"forbidden","message":"仅允许本机页面调用"}'
    continue
  }

  if ($path -eq '/ping') {
    $eng = ''
    $trust = 'unknown'
    try {
      $probe = New-Object -ComObject Word.Application
      $ver = ''; try { $ver = [string]$probe.Version } catch { }
      $eng = 'Word ' + $ver
      $probe.Quit()
      [void][Runtime.InteropServices.Marshal]::ReleaseComObject($probe)
      $key = "HKCU:\Software\Microsoft\Office\$ver\Word\Security"
      $prop = Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue
      if ($null -eq $prop) { $trust = 'off' } elseif ([int]$prop.AccessVBOM -eq 1) { $trust = 'on' } else { $trust = 'off' }
    } catch {
      try {
        $probe = New-Object -ComObject KWps.Application
        $ver = ''; try { $ver = [string]$probe.Version } catch { }
        $eng = 'WPS ' + $ver
        $probe.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($probe)
      } catch { $eng = '' }
    }
    Write-Response $ctx 200 ('{"ok":true,"engine":' + (New-JsonText $eng) + ',"vbaTrust":' + (New-JsonText $trust) + '}')
    continue
  }

  if ($path -eq '/vbatrust' -and $ctx.Request.HttpMethod -eq 'POST') {
    if ($client -ne 'docpages') {
      Write-Response $ctx 403 '{"ok":false,"error":"forbidden","message":"缺少调用标识"}'
      continue
    }
    $on = ($ctx.Request.QueryString['on'] -eq '1')
    try {
      Write-Response $ctx 200 (Set-VbaTrust -On $on)
    } catch {
      Write-Response $ctx 200 ('{"ok":false,"error":"exception","message":' + (New-JsonText $_.Exception.Message) + '}')
    }
    continue
  }

  if ($path -eq '/run' -and $ctx.Request.HttpMethod -eq 'POST') {
    if ($client -ne 'docpages') {
      Write-Response $ctx 403 '{"ok":false,"error":"forbidden","message":"缺少调用标识"}'
      continue
    }
    $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
    $body = $sr.ReadToEnd()
    $sr.Close()
    try {
      $json = Invoke-DocPages $body
      Write-Response $ctx 200 $json
    } catch {
      Write-Response $ctx 200 ('{"ok":false,"error":"exception","message":' + (New-JsonText $_.Exception.Message) + '}')
    }
    continue
  }

  Write-Response $ctx 404 '{"ok":false,"error":"not_found"}'
}

$listener.Stop()
