param(
    [string]$SourceWorkbook = "C:\Users\Leandro\OneDrive\Ambiente de Trabalho\Sistema Financeiro\Sistema_Gestao_Escolar_Financeira_Fase3.xlsm",
    [string]$TargetWorkbook = "C:\Users\Leandro\OneDrive\Ambiente de Trabalho\Sistema Financeiro\Sistema_Gestao_Escolar_Financeira_Fase4.xlsm",
    [string]$ModulesPath = "C:\Users\Leandro\OneDrive\Ambiente de Trabalho\Sistema Financeiro\vba"
)

$ErrorActionPreference = "Stop"

$moduleFiles = @(
    "modUtilitarios.bas",
    "modNavegacao.bas",
    "modCadastros.bas",
    "modMatricula.bas",
    "modFinanceiro.bas",
    "modDashboard.bas"
)

$moduleNames = @(
    "modUtilitarios",
    "modNavegacao",
    "modCadastros",
    "modMatricula",
    "modFinanceiro",
    "modDashboard"
)

if (-not (Test-Path -LiteralPath $SourceWorkbook)) {
    throw "Arquivo origem nao encontrado: $SourceWorkbook"
}

if (-not (Test-Path -LiteralPath $ModulesPath)) {
    throw "Pasta de modulos nao encontrada: $ModulesPath"
}

foreach ($file in $moduleFiles) {
    $fullPath = Join-Path $ModulesPath $file
    if (-not (Test-Path -LiteralPath $fullPath)) {
        throw "Modulo ausente: $fullPath"
    }
}

$SourceWorkbook = (Resolve-Path -LiteralPath $SourceWorkbook).Path
$TargetWorkbook = [System.IO.Path]::GetFullPath($TargetWorkbook)

$excelApp = $null
$workbook = $null
$vbProject = $null

try {
    $attempt = 0
    do {
        $attempt++
        try {
            $workbook = [System.Runtime.InteropServices.Marshal]::BindToMoniker($SourceWorkbook)
        }
        catch {
            if ($attempt -ge 8) { throw }
            Start-Sleep -Seconds 2
        }
    } while ($workbook -eq $null)

    $excelApp = $workbook.Application
    $excelApp.Visible = $false
    $excelApp.DisplayAlerts = $false

    try {
        $vbProject = $workbook.VBProject
    }
    catch {
        throw @"
Nao foi possivel acessar o projeto VBA.
Ative no Excel: Arquivo > Opcoes > Central de Confiabilidade > Configuracoes da Central de Confiabilidade > Configuracoes de Macro >
marque "Confiar no acesso ao modelo de objeto do projeto VBA".
"@
    }

    foreach ($moduleName in $moduleNames) {
        foreach ($component in @($vbProject.VBComponents)) {
            if ($component.Name -eq $moduleName) {
                $vbProject.VBComponents.Remove($component)
                break
            }
        }
    }

    foreach ($moduleFile in $moduleFiles) {
        $modulePath = Join-Path $ModulesPath $moduleFile
        [void]$vbProject.VBComponents.Import($modulePath)
    }

    if (Test-Path -LiteralPath $TargetWorkbook) {
        Remove-Item -LiteralPath $TargetWorkbook -Force
    }

    $workbook.SaveCopyAs($TargetWorkbook)
    Write-Output "Importacao VBA concluida: $TargetWorkbook"
}
catch {
    Write-Error $_
    exit 1
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($false)
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }

    if ($excelApp -ne $null) {
        $excelApp.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excelApp) | Out-Null
    }

    if ($vbProject -ne $null) {
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($vbProject) | Out-Null
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
