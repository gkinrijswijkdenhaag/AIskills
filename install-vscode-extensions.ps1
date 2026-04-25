$ErrorActionPreference = "Stop"

$extensionsFile = Join-Path $PSScriptRoot ".vscode\extensions.json"

if (-not (Get-Command code -ErrorAction SilentlyContinue)) {
    Write-Error "The VS Code CLI command 'code' is not available in PATH. Verify this with 'code --version' and add VS Code to PATH if needed."
    exit 1
}

if (-not (Test-Path $extensionsFile)) {
    Write-Error "Workspace extension manifest not found: $extensionsFile"
    exit 1
}

try {
    $recommendations = (Get-Content $extensionsFile -Raw | ConvertFrom-Json).recommendations
}
catch {
    Write-Error "Failed to parse workspace extension manifest '$extensionsFile'. $_"
    exit 1
}

if (-not $recommendations -or $recommendations.Count -eq 0) {
    Write-Host "No workspace extension recommendations were found in $extensionsFile."
    exit 0
}

$failed = [System.Collections.Generic.List[string]]::new()

foreach ($extensionId in $recommendations) {
    Write-Host "Installing VS Code extension: $extensionId"
    & code --install-extension $extensionId --force
    if ($LASTEXITCODE -ne 0) {
        $failed.Add($extensionId)
    }
}

if ($failed.Count -gt 0) {
    Write-Error ("Failed to install these VS Code extensions: " + ($failed -join ", "))
    exit 1
}

Write-Host ("VS Code extension installation complete: {0} extension(s) installed or updated." -f $recommendations.Count)
