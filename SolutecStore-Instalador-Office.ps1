# SolutecStore | Instalador Microsoft Office en linea
# Ejecutar como administrador. Requiere Internet y licencia valida.
$ErrorActionPreference = 'Stop'
$admin = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $admin.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host 'Abra PowerShell como administrador.' -ForegroundColor Red
    return
}
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$products = [ordered]@{
    '1' = @{Name='Office 2021 LTSC Professional Plus'; ID='ProPlus2021Volume'; Channel='PerpetualVL2021'}
    '2' = @{Name='Office 2021 Professional Plus Retail'; ID='ProPlus2021Retail'; Channel='Current'}
    '3' = @{Name='Office 2024 LTSC Professional Plus'; ID='ProPlus2024Volume'; Channel='PerpetualVL2024'}
    '4' = @{Name='Office 2024 Professional Plus Retail'; ID='ProPlus2024Retail'; Channel='Current'}
    '5' = @{Name='Project Professional 2021 (Volumen)'; ID='ProjectPro2021Volume'; Channel='PerpetualVL2021'}
    '6' = @{Name='Project Professional 2024 (Volumen)'; ID='ProjectPro2024Volume'; Channel='PerpetualVL2024'}
    '7' = @{Name='Visio LTSC Professional 2021'; ID='VisioPro2021Volume'; Channel='PerpetualVL2021'}
    '8' = @{Name='Visio LTSC Professional 2024'; ID='VisioPro2024Volume'; Channel='PerpetualVL2024'}
    '9' = @{Name='Microsoft 365 / Office 365'; ID='O365ProPlusRetail'; Channel='Current'}
}

$languages = [ordered]@{
    '1' = @{Name='Espanol'; ID='es-es'}
    '2' = @{Name='Ingles'; ID='en-us'}
    '3' = @{Name='Frances'; ID='fr-fr'}
    '4' = @{Name='Italiano'; ID='it-it'}
    '5' = @{Name='Aleman'; ID='de-de'}
    '6' = @{Name='Portugues (Brasil)'; ID='pt-br'}
    '7' = @{Name='Portugues (Portugal)'; ID='pt-pt'}
}

$officeApps = [ordered]@{
    '1' = @{Name='Word'; ID='Word'}
    '2' = @{Name='Excel'; ID='Excel'}
    '3' = @{Name='PowerPoint'; ID='PowerPoint'}
    '4' = @{Name='Outlook'; ID='Outlook'}
    '5' = @{Name='Access'; ID='Access'}
    '6' = @{Name='Publisher'; ID='Publisher'}
    '7' = @{Name='OneNote'; ID='OneNote'}
    '8' = @{Name='Teams'; ID='Teams'}
}

function Read-Choice($prompt, $allowed) {
    do {
        $choice = (Read-Host $prompt).Trim().ToUpper()
        if ($allowed -contains $choice) { return $choice }
        Write-Host 'Opcion invalida.' -ForegroundColor Yellow
    } while ($true)
}

function Test-MicrosoftSignature($file) {
    $sig = Get-AuthenticodeSignature -FilePath $file
    if ($sig.Status -ne 'Valid' -or -not $sig.SignerCertificate -or
        $sig.SignerCertificate.Subject -notmatch '(?i)(?:CN|O)=Microsoft Corporation(?:,|$)') {
        throw "No se pudo validar la firma oficial de Microsoft: $file"
    }
}

function Get-ODT($folder) {
    $odt = Join-Path $folder 'odt.exe'
    $setup = Join-Path $folder 'setup.exe'
    $ok = $false

    # 1. Intentar con winget (incluido en Windows 10/11)
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        try {
            Write-Host 'Descargando ODT via Winget...' -ForegroundColor Cyan
            winget install --id Microsoft.OfficeDeploymentTool --exact --silent --accept-package-agreements --accept-source-agreements --location $folder | Out-Null
            if (Test-Path -LiteralPath $setup) {
                Test-MicrosoftSignature $setup
                return $setup
            }
        } catch {}
    }

    # 2. Intentar descarga directa desde el portal actualizado de Microsoft
    $urls = @(
        'https://www.microsoft.com/en-us/download/details.aspx?id=49117',
        'https://microsoft.com'
    )
    foreach ($u in $urls) {
        try {
            if ($u -like '*details.aspx*') {
                $html = (Invoke-WebRequest -Uri $u -UseBasicParsing -TimeoutSec 30).Content
                $match = [regex]::Match($html, 'https://download\.microsoft\.com/download/[^"''\s<>]+?officedeploymenttool_[0-9-]+\.exe')
                if (-not $match.Success) { continue }
                $u = $match.Value
            }
            Write-Host 'Descargando Office Deployment Tool...' -ForegroundColor Cyan
            Invoke-WebRequest -Uri $u -OutFile $odt -UseBasicParsing -TimeoutSec 120
            Test-MicrosoftSignature $odt
            $ok = $true; break
        } catch {}
    }

    # 3. Respaldo manual solo si fallan los metodos automaticos
    if (-not $ok) {
        $page = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117'
        Write-Host "Descargue el ODT manualmente desde: $page" -ForegroundColor Yellow
        Start-Process $page
        $local = (Read-Host 'Ruta completa del EXE descargado (0 para cancelar)').Trim().Trim('"')
        if ($local -eq '0') { throw 'Operacion cancelada.' }
        Test-MicrosoftSignature $local
        Copy-Item -LiteralPath $local -Destination $odt -Force
    }

    $p = Start-Process -FilePath $odt -ArgumentList ('/quiet /extract:"{0}"' -f $folder) -Wait -PassThru
    if ($p.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $setup)) {
        throw "Error al extraer ODT: $($p.ExitCode)"
    }
    Test-MicrosoftSignature $setup
    return $setup
}


$setup = $null
$folder = $null
do {
    Clear-Host
    Write-Host 'SOLUTECSTORE | INSTALADOR MICROSOFT OFFICE' -ForegroundColor Yellow
    foreach ($key in $products.Keys) { Write-Host "[$key] $($products[$key].Name)" }
    Write-Host '[0] Salir'
    $pick = Read-Choice 'Producto' (@($products.Keys)+'0')
    if ($pick -eq '0') { break }
    $product = $products[$pick].Clone()

    if ($pick -eq '9') {
        Write-Host '[1] Enterprise E3/E5  [2] Business Standard/Premium  [3] Personal/Familia  [0] Volver'
        $plan = Read-Choice 'Plan de Microsoft 365' @('0','1','2','3')
        if ($plan -eq '0') { continue }
        switch ($plan) {
            '2' {$product.ID='O365BusinessRetail'}
            '3' {$product.ID='O365HomePremRetail'}
        }
    }

    $excludeXml = ''
    $selectedAppsText = 'Todos los incluidos en el paquete'
    if (@('1','2','3','4','9') -contains $pick) {
        Write-Host "`nProgramas a instalar:" -ForegroundColor Yellow
        Write-Host '[1] Instalar TODO el paquete completo'
        Write-Host '[2] Elegir programas especificos (Word, Excel, PowerPoint, etc.)'
        $appMode = Read-Choice 'Opcion' @('1','2')

        if ($appMode -eq '2') {
            Write-Host "`nEscriba los numeros separados por coma (Ej: 1,2,3 para Word, Excel y PowerPoint):" -ForegroundColor Cyan
            foreach ($k in $officeApps.Keys) { Write-Host "[$k] $($officeApps[$k].Name)" }
            do {
                $rawSelection = (Read-Host 'Programas').Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $officeApps.Contains($_) } | Select-Object -Unique
                if ($rawSelection.Count -gt 0) { break }
                Write-Host 'Debe seleccionar al menos un programa valido (ej. 1,2,3).' -ForegroundColor Yellow
            } while ($true)

            $includedNames = @()
            foreach ($k in $officeApps.Keys) {
                if ($rawSelection -contains $k) {
                    $includedNames += $officeApps[$k].Name
                } else {
                    if ($officeApps[$k].ID -eq 'Publisher' -and $pick -in @('3','4')) { continue }
                    $excludeXml += "`n      <ExcludeApp ID=`"$($officeApps[$k].ID)`" />"
                }
            }
            $excludeXml += "`n      <ExcludeApp ID=`"Groove`" />`n      <ExcludeApp ID=`"Lync`" />"
            $selectedAppsText = $includedNames -join ', '
        }
    }

    Write-Host "`nSeleccione el idioma:" -ForegroundColor Yellow
    foreach ($key in $languages.Keys) { Write-Host "[$key] $($languages[$key].Name)" }
    Write-Host '[0] Volver'
    $lang = Read-Choice 'Idioma' (@($languages.Keys)+'0')
    if ($lang -eq '0') { continue }
    $language = $languages[$lang]

    $existing = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if ($existing.Platform -eq 'x86') { $arch='32' }
    elseif ($existing.Platform -eq 'x64') { $arch='64' }
    elseif ([Environment]::Is64BitOperatingSystem) {
        Write-Host "`n[1] 64 bits (recomendado)  [2] 32 bits"
        $bits = Read-Choice 'Arquitectura' @('1','2')
        if ($bits -eq '1') {$arch='64'} else {$arch='32'}
    } else { $arch='32' }

    Write-Host "`n----------------------------------------" -ForegroundColor DarkGray
    Write-Host "Producto: $($product.Name) | $($product.ID)" -ForegroundColor Cyan
    Write-Host "Programas: $selectedAppsText" -ForegroundColor Cyan
    Write-Host "Idioma: $($language.Name) | Arquitectura: $arch bits"
    Write-Host "----------------------------------------" -ForegroundColor DarkGray

    if ($existing.ProductReleaseIds) {
        Write-Warning "Office existente: $($existing.ProductReleaseIds). Revise compatibilidad de canales y ediciones."
    }
    Write-Host 'Cierre las aplicaciones de Office. Al confirmar acepta los terminos de licencia.'
    if ((Read-Choice 'Instalar? (S/N)' @('S','N')) -ne 'S') { continue }

    try {
        if (-not $setup -or -not (Test-Path -LiteralPath $setup)) {
            $folder = Join-Path $env:TEMP ('SolutecStore-Office-'+[guid]::NewGuid().ToString('N'))
            New-Item -ItemType Directory -Path $folder | Out-Null
            $setup = Get-ODT $folder
        }
        $config = Join-Path $folder 'configuration.xml'
        $xml = @"
<Configuration>
  <Add OfficeClientEdition="$arch" Channel="$($product.Channel)">
    <Product ID="$($product.ID)">
      <Language ID="$($language.ID)" />$excludeXml
    </Product>
  </Add>
  <Display Level="Full" AcceptEULA="TRUE" />
  <Updates Enabled="TRUE" />
</Configuration>
"@
        ([xml]$xml).Save($config)
        Write-Host 'Descargando e instalando desde Microsoft...' -ForegroundColor Cyan
        $p = Start-Process -FilePath $setup -ArgumentList ('/configure "{0}"' -f $config) -WorkingDirectory $folder -Wait -PassThru
        if ($p.ExitCode -ne 0) {
            throw "Error de instalacion: $($p.ExitCode). Revise los registros en %TEMP%."
        }
        Write-Host 'ODT finalizo correctamente. Active con su licencia o cuenta.' -ForegroundColor Green
    } catch {
        Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    }
    $null = Read-Host 'Presione Enter para regresar al menu'
    } while ($true)
Write-Host 'Gracias por utilizar SolutecStore.' -ForegroundColor Cyan

