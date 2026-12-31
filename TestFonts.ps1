param([string]$Editor="$PSScriptRoot\bin\Editor.exe")
$ErrorActionPreference='Stop'
$work=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ('Iguana-fonts-'+[guid]::NewGuid()))
$utf8=[Text.UTF8Encoding]::new($false)
$expression='V_{\mathrm{ef}}=\sqrt{\frac{1}{T}\int_0^T v^2(t)\,\mathrm{d}t}'
$names=@('Computer Modern','Cambria Math','TeX Gyre Termes Math','TeX Gyre Pagella Math','STIX Two Math','Fira Math')
function Test-MathFont([string]$Name,[string]$Source,[string]$Expected,[switch]$Quick) {
    $folder=New-Item -ItemType Directory -Path (Join-Path $work.FullName ([guid]::NewGuid().ToString('N')))
    $raw="16"+[char]10+$Source
    [IO.File]::WriteAllText("$folder\input",$raw,$utf8)
    if($Name){[IO.File]::WriteAllText("$folder\font",$Name,$utf8)}
    if($Quick){[IO.File]::WriteAllText("$folder\quick",'1',$utf8)}
    $proc=Start-Process -FilePath $Editor -ArgumentList ('"'+$folder.FullName+'" --test') -WindowStyle Hidden -PassThru -Wait
    if($proc.ExitCode -ne 0){throw (Get-Content "$folder\error" -Raw)}
    if([IO.File]::ReadAllText("$folder\result") -cne $raw){throw "LaTeX changed for $Name"}
    if([IO.File]::ReadAllText("$folder\font") -cne $Expected){throw "Wrong font for $Name"}
    $engine=if($Quick){'quick'}else{'tex'}
    if([IO.File]::ReadAllText("$folder\engine") -cne $engine){throw "Wrong mode for $Name"}
    if((Get-Item "$folder\formula.png").Length -lt 100){throw "Empty output for $Name"}
    Write-Host "PASS $Expected ($engine)"
    return (Get-FileHash -LiteralPath "$folder\formula.png").Hash
}
Write-Host "Results in $work"
$hashes=foreach($name in $names){Test-MathFont $name $expression $name}
if(($hashes|Sort-Object -Unique).Count -ne 6){throw 'Expected six distinct outputs'}
$legacy=Test-MathFont '' $expression $names[0]
if($legacy -ne $hashes[0]){throw 'Legacy appearance changed'}
$unknown=Test-MathFont 'unknown' $expression $names[0]
if($unknown -ne $hashes[0]){throw 'Unknown font fallback failed'}
$null=Test-MathFont $names[2] 'E=mc^2' $names[0] -Quick
$document='\documentclass{article}\usepackage{unicode-math}\begin{document}\['+$expression+'\]\end{document}'
$null=Test-MathFont $names[4] $document $names[4]
Write-Host 'All font tests passed.'
