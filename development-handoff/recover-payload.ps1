param(
    [Parameter(Mandatory=$true)][string]$ManagedSetup,
    [Parameter(Mandatory=$true)][ValidatePattern('^[0-9A-Fa-f]{64}$')][string]$Sha256,
    [Parameter(Mandatory=$true)][string]$Output
)
$ErrorActionPreference = 'Stop'
$file = (Resolve-Path -LiteralPath $ManagedSetup).Path
if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $Sha256) {
    throw 'Managed setup SHA256 mismatch.'
}
if (Test-Path -LiteralPath $Output) { throw 'Output already exists.' }
# Load only a trusted, hash-verified managed setup. No entry point is called.
$assembly = [Reflection.Assembly]::LoadFile($file)
$stream = $assembly.GetManifestResourceStream('Payload')
if (-not $stream) { throw 'Payload resource not found.' }
try {
    $target = [IO.File]::Open($Output, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
    try { $stream.CopyTo($target) } finally { $target.Dispose() }
} finally { $stream.Dispose() }
Get-FileHash -LiteralPath $Output -Algorithm SHA256
