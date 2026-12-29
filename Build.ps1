$ErrorActionPreference='Stop'
$fx="$env:windir\Microsoft.NET\Framework64\v4.0.30319"
& "$fx\csc.exe" /nologo /codepage:65001 /target:winexe /out:bin\Editor.exe /r:bin\WpfMath.dll,bin\WpfMath.Shared.dll /lib:"$fx\WPF" /r:PresentationCore.dll,PresentationFramework.dll,WindowsBase.dll,System.Xaml.dll Editor.cs Latex.cs
if($LASTEXITCODE){throw 'Editor'}
& "$fx\csc.exe" /nologo /codepage:65001 /target:library /out:bin\Iguana.dll Iguana.cs
if($LASTEXITCODE){throw 'Iguana'}
& "$fx\csc.exe" /nologo /codepage:65001 /out:TestWord.exe Iguana.cs TestWord.cs
if($LASTEXITCODE){throw 'TestWord'}

