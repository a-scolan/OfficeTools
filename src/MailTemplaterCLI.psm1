# Module loader
# Load private functions first (helpers not exported)
$privateScripts = Get-ChildItem -Path (Join-Path $PSScriptRoot "Private") -Filter *.ps1 -ErrorAction SilentlyContinue
foreach ($script in $privateScripts) {
    . $script.FullName
}

# Load public functions
$publicScripts = Get-ChildItem -Path (Join-Path $PSScriptRoot "Public") -Filter *.ps1 -ErrorAction SilentlyContinue
foreach ($script in $publicScripts) {
    . $script.FullName
}

# Get all functions defined in this module (from Public folder scripts)
$exportedFunctions = @()
foreach ($script in $publicScripts) {
    $ast = [System.Management.Automation.Language.Parser]::ParseInput((Get-Content $script.FullName -Raw), [ref]$null, [ref]$null)
    $functions = $ast.FindAll({$args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst]}, $false)
    $exportedFunctions += $functions.Name
}

Export-ModuleMember -Function $exportedFunctions
