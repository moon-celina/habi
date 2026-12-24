# 하비가 쓰는 글꼴(글꼴목록.txt)이 이 PC에 있는지 보고 빠진 것만 넣는다(판 33, 결정 243). install.ps1·update.ps1이 부른다.
#   -Source <폴더>: 처음 설치 zip의 fonts. 거기 없거나 해시가 다르면 글꼴목록.txt의 주소에서 그 글꼴만 받는다. 이미 깔린 글꼴은 지우거나 덮지 않는다.
#   돌려주는 것: Added(새로 넣은 파일 이름) · Missing(아직 없는 파일 이름) · Why(마지막 까닭)
param([Parameter(Mandatory)][string]$FontDir, [Parameter(Mandatory)][string]$FontReg, [string]$Source)
$ErrorActionPreference = 'Stop'
$lines = @(Get-Content -LiteralPath (Join-Path $PSScriptRoot '글꼴목록.txt') -Encoding UTF8)
$urls = @($lines | Where-Object { $_ -match '^주소=(.+)$' } | ForEach-Object { $_.Substring(3).Trim() })
$added = @(); $missing = @(); $why = ''
$real = $FontReg -like '*\Windows NT\CurrentVersion\Fonts'   # 시험용 열쇠면 윈도우에 글꼴을 알리지 않는다
foreach ($l in $lines) {
    if ($l -notmatch '^([0-9A-Fa-f]{64})  (.+)$') { continue }
    $want = $Matches[1]; $name = $Matches[2].Trim(); $dst = Join-Path $FontDir $name; $val = "$([IO.Path]::GetFileNameWithoutExtension($name)) (TrueType)"
    if ((Test-Path (Join-Path $env:WINDIR "Fonts\$name")) -or ((Test-Path -LiteralPath $dst) -and (Get-ItemProperty $FontReg -Name $val -ErrorAction SilentlyContinue))) { continue }
    $tmp = Join-Path $env:TEMP "하비글꼴_$([guid]::NewGuid().ToString('N')).ttf"
    try {
        New-Item -ItemType Directory -Force $FontDir | Out-Null; if (-not (Test-Path $FontReg)) { New-Item -Force $FontReg | Out-Null }
        if (-not (Test-Path -LiteralPath $dst)) {
            $ok = $false
            foreach ($from in @(if ($Source) { Join-Path $Source $name }) + @($urls | ForEach-Object { $_ + $name })) {
                try {
                    if ($from -match '^https?://') {
                        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultCredentials
                        $ProgressPreference = 'SilentlyContinue'; Invoke-WebRequest $from -OutFile $tmp -UseBasicParsing -UseDefaultCredentials -TimeoutSec 120
                    } else { Copy-Item -LiteralPath $from $tmp -Force }
                    if ((Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash -eq $want) { $ok = $true; break }
                    $why = "$name 내용이 목록과 다름"
                } catch { $why = $_.Exception.Message }
            }
            if (-not $ok) { throw $why }
            Copy-Item -LiteralPath $tmp $dst
        }
        New-ItemProperty $FontReg -Name $val -Value $dst -PropertyType String -Force | Out-Null
        if ($real) {
            if (-not ('Hb.FontAdd' -as [type])) { Add-Type -Namespace Hb -Name FontAdd -MemberDefinition '[DllImport("gdi32.dll", CharSet=CharSet.Unicode)] public static extern int AddFontResourceW(string f);' }
            [void][Hb.FontAdd]::AddFontResourceW($dst)
        }
        $added += $name
    } catch { $missing += $name; $why = $_.Exception.Message }
    finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
}
[pscustomobject]@{ Added = $added; Missing = $missing; Why = $why }
