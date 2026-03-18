Param(
    [switch]$Windowed
)

& "$PSScriptRoot\build\build_exes.ps1" @PSBoundParameters
