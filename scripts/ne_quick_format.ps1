# Compatibility entry point. Always publish a new DOCX via the unified formatter.
[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$Docx, [string]$Out, [string]$StyleName,
      [ValidateSet('auto','word','wps')][string]$Application='auto',
      [int]$TimeoutSeconds=90, [switch]$KeepWord)
$ErrorActionPreference='Stop'
$source=(Resolve-Path -LiteralPath $Docx).Path
if (!$Out) { $Out=Join-Path ([IO.Path]::GetDirectoryName($source)) (([IO.Path]::GetFileNameWithoutExtension($source))+'_formatted.docx') }
$arguments=@('-B','-X','utf8',(Join-Path $PSScriptRoot 'format_ne_docx.py'),$source,'--out',$Out,'--engine',$Application,'--timeout',$TimeoutSeconds)
if ($StyleName) { $arguments+=@('--style',$StyleName) }
& python @arguments
exit $LASTEXITCODE
