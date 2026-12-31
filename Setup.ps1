param([switch]$Remove)
$ErrorActionPreference='Stop'
$id='IguanaWord.Connect'
$guid='{94809F6F-6782-4732-B7AF-5AE889C48706}'
$root='HKCU:\Software\Classes'
$addin="HKCU:\Software\Microsoft\Office\Word\Addins\$id"
$cls="$root\CLSID\$guid"
$base=Join-Path $env:LOCALAPPDATA 'IguanaWord'
$dest=Join-Path $base 'v2.6'
$opened=Get-Process WINWORD -ErrorAction SilentlyContinue
if($opened -and ($Remove -or (Test-Path "$dest\Iguana.dll"))){throw 'Close all Word windows and try again.'}
if($Remove){
    foreach($key in @($addin,$cls,"$root\$id")){
        if(Test-Path -LiteralPath $key){Remove-Item -LiteralPath $key -Recurse -Force}
    }
    foreach($dir in $dest,(Join-Path $base 'v2.5'),(Join-Path $base 'v2.4'),(Join-Path $base 'v2.3'),(Join-Path $base 'v2.2'),(Join-Path $base 'v2.1'),(Join-Path $base 'v2'),$base){
      foreach($file in 'Iguana.dll','Editor.exe','WpfMath.dll','WpfMath.Shared.dll','LICENSE.txt','tools.txt'){
        $path=Join-Path $dir $file
        if(Test-Path -LiteralPath $path){Remove-Item -LiteralPath $path -Force}
      }
    }
    Write-Host 'Add-in removed.'
    return
}
New-Item -ItemType Directory -Force -Path $dest | Out-Null
Copy-Item "$PSScriptRoot\bin\*" $dest -Force
$tools=@()
$runtime=Get-AppxPackage -Name 'OpenAI.CodexPrimaryRuntime*' -ErrorAction SilentlyContinue | Sort-Object Version -Descending | Select-Object -First 1
foreach($name in 'tectonic.exe','pdfinfo.exe','pdftoppm.exe'){
    $cmd=Get-Command $name -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if($cmd){$tools+=$cmd.Source;continue}
    if($runtime){
        $folder=if($name -eq 'tectonic.exe'){'tectonic'}else{'poppler\Library\bin'}
        $path=Join-Path $runtime.InstallLocation "dependencies\native\$folder\$name"
        if(Test-Path $path){$tools+=$path;continue}
    }
    Write-Warning "Set the path to $name in $dest\tools.txt to use LaTeX mode."
}
if($tools.Count -eq 3){$tools | Set-Content "$dest\tools.txt" -Encoding utf8}
$dll=Join-Path $dest 'Iguana.dll'
$assembly=[Reflection.AssemblyName]::GetAssemblyName($dll).FullName
function Set-IguanaKey($key,$value){
    New-Item -Path $key -Force | Out-Null
    Set-Item -LiteralPath $key -Value $value
}
Set-IguanaKey "$root\$id" 'Iguana LaTeX'
Set-IguanaKey "$root\$id\CLSID" $guid
Set-IguanaKey $cls 'Iguana LaTeX'
Set-IguanaKey "$cls\ProgID" $id
$server="$cls\InprocServer32"
Set-IguanaKey $server 'mscoree.dll'
Set-ItemProperty $server ThreadingModel Both
Set-ItemProperty $server Class Connect
Set-ItemProperty $server Assembly $assembly
Set-ItemProperty $server RuntimeVersion 'v4.0.30319'
Set-ItemProperty $server CodeBase ([uri]$dll).AbsoluteUri
New-Item -Path $addin -Force | Out-Null
Set-ItemProperty $addin FriendlyName 'Iguana LaTeX'
Set-ItemProperty $addin Description 'LaTeX, TikZ and cross-references in Word'
New-ItemProperty $addin LoadBehavior -PropertyType DWord -Value 3 -Force | Out-Null
Write-Host 'Installed. Open Word and select the Iguana LaTeX tab.'

