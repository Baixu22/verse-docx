param([Parameter(Mandatory=$true)][string]$Stylesheet)
$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$transform = [System.Xml.Xsl.XslCompiledTransform]::new()
$transform.Load($Stylesheet, [System.Xml.Xsl.XsltSettings]::Default, $null)
$settings = [System.Xml.XmlReaderSettings]::new()
$settings.XmlResolver = $null
$settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
$output = $transform.OutputSettings.Clone()
$output.OmitXmlDeclaration = $true
$items = [Console]::In.ReadToEnd() | ConvertFrom-Json
foreach ($item in $items) {
  $reader = [System.Xml.XmlReader]::Create([System.IO.StringReader]::new($item), $settings)
  $buffer = [System.Text.StringBuilder]::new()
  $writer = [System.Xml.XmlWriter]::Create($buffer, $output)
  try { $transform.Transform($reader, $null, $writer) }
  finally { $writer.Dispose(); $reader.Dispose() }
  [Console]::WriteLine((ConvertTo-Json -InputObject $buffer.ToString() -Compress))
}
