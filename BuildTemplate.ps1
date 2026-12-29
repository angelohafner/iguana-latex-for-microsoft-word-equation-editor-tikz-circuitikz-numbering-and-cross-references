$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Copy-Item EnglishBase.dotm IguanaLaTeX.dotm -Force
$z=[IO.Compression.ZipFile]::Open("$pwd\IguanaLaTeX.dotm",'Update')
function Set-TemplatePart($name,$data){
    $e=$z.GetEntry($name)
    if($e){$e.Delete()}
    $writer=[IO.StreamWriter]::new($z.CreateEntry($name).Open(),[Text.UTF8Encoding]::new($false))
    $writer.Write($data)
    $writer.Dispose()
}
try {
    if(!$z.GetEntry("word/vbaProject.bin")){throw "VBA missing"}
    $s=[IO.StreamReader]::new($z.GetEntry('_rels/.rels').Open())
    $rels=$s.ReadToEnd()
    $s.Close()
    Set-TemplatePart '_rels/.rels' $rels.Replace('</Relationships>','<Relationship Id="rIguana" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/></Relationships>')
    Set-TemplatePart 'customUI/customUI.xml' @"
<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">
  <ribbon><tabs><tab id="iwTab" label="Iguana LaTeX" getVisible="IguanaTabVisible">
    <group id="iwMain" label="Formulas">
      <button id="iwInsert" size="large" label="New Formula" imageMso="EquationInsert" onAction="IguanaAction"/>
      <button id="iwEdit" size="large" label="Edit Formula" imageMso="EditText" onAction="IguanaAction"/>
      <button id="iwCopy" size="large" label="Copy LaTeX" imageMso="Copy" onAction="IguanaAction"/>
    </group>
    <group id="iwLinks" label="References">
      <button id="iwNumber" size="large" label="Number Equation" imageMso="Numbering" onAction="IguanaAction"/>
      <button id="iwCite" size="large" label="Cross-reference" imageMso="HyperlinkInsert" onAction="IguanaAction"/>
    </group>
  </tab></tabs></ribbon>
</customUI>
"@
}finally{$z.Dispose()}


