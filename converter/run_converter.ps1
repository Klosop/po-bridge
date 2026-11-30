Set-StrictMode -Version Latest

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$OutputDir = Join-Path $Root "output"
$WorkDir = Join-Path $OutputDir "work"

function Ensure-OutputDir {
    if (-not (Test-Path -LiteralPath $OutputDir)) {
        New-Item -ItemType Directory -Path $OutputDir | Out-Null
    }
    if (-not (Test-Path -LiteralPath $WorkDir)) {
        New-Item -ItemType Directory -Path $WorkDir | Out-Null
    }
}

function Get-DefaultShopWorkbook {
    $xlsx = Get-ChildItem -LiteralPath $Root -Filter "*.xlsx" -File |
        Where-Object { $_.Name -notlike "accurate_template*" } |
        Select-Object -First 1
    if ($xlsx) {
        return $xlsx.FullName
    }

    $xls = Get-ChildItem -LiteralPath $Root -Filter "*.xls" -File | Select-Object -First 1
    if ($xls) {
        return $xls.FullName
    }

    return ""
}

function Get-DefaultReferenceXml {
    $xml = Get-ChildItem -LiteralPath $Root -Filter "*.xml" -File |
        Where-Object {
            $_.DirectoryName -eq $Root -and
            $_.Name -notlike "*_Log*.xml" -and
            $_.Name -ne "item-reference.xml"
        } |
        Select-Object -First 1
    if ($xml) {
        return $xml.FullName
    }

    return ""
}

function Read-PathValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Prompt,
        [string]$Default = ""
    )

    if ($Default) {
        $value = Read-Host "$Prompt [$Default]"
        if ([string]::IsNullOrWhiteSpace($value)) {
            return $Default
        }
        return Remove-SurroundingQuotes $value
    }

    return Remove-SurroundingQuotes (Read-Host $Prompt)
}

function Remove-SurroundingQuotes {
    param(
        [string]$Value
    )

    $trimmed = $Value.Trim()
    if (
        ($trimmed.StartsWith('"') -and $trimmed.EndsWith('"')) -or
        ($trimmed.StartsWith("'") -and $trimmed.EndsWith("'"))
    ) {
        return $trimmed.Substring(1, $trimmed.Length - 2)
    }

    return $trimmed
}

function Resolve-UserPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PathValue
    )

    if ([System.IO.Path]::IsPathRooted($PathValue)) {
        return $PathValue
    }

    return Join-Path $Root $PathValue
}

function Get-NextPono {
    param(
        [string]$Pono
    )

    if ([string]::IsNullOrWhiteSpace($Pono)) {
        return ""
    }

    $matches = [regex]::Matches($Pono, "\d+")
    if ($matches.Count -eq 0) {
        return ""
    }

    $match = $matches[$matches.Count - 1]
    $numberText = $match.Value
    $nextNumber = ([int]$numberText + 1).ToString().PadLeft($numberText.Length, "0")
    return $Pono.Substring(0, $match.Index) + $nextNumber + $Pono.Substring($match.Index + $match.Length)
}

function Read-OptionalValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Prompt,
        [string]$Default = ""
    )

    if ($Default) {
        $value = Read-Host "$Prompt [$Default]"
        if ([string]::IsNullOrWhiteSpace($value)) {
            return $Default
        }
        return $value.Trim()
    }

    return (Read-Host $Prompt).Trim()
}

function Invoke-Converter {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Arguments
    )

    Push-Location $Root
    try {
        & python -m accurate5_converter @Arguments
        if ($LASTEXITCODE -ne 0) {
            throw "Converter exited with code $LASTEXITCODE"
        }
    }
    finally {
        Pop-Location
    }
}

function Convert-XmlToTemplate {
    Ensure-OutputDir
    $defaultXml = Get-DefaultReferenceXml
    $xml = Resolve-UserPath (Read-PathValue "Accurate XML path" $defaultXml)
    $output = Resolve-UserPath (Read-PathValue "Output template path" (Join-Path $WorkDir "accurate_template.xlsx"))
    Invoke-Converter @("xml-to-template", $xml, $output)
}

function Convert-TemplateToXml {
    Ensure-OutputDir
    $template = Resolve-UserPath (Read-PathValue "Template .xlsx path" (Join-Path $WorkDir "shop_purchase-order_template.xlsx"))
    $output = Resolve-UserPath (Read-PathValue "Output XML path" (Join-Path $OutputDir "accurate_import.xml"))
    $branchCode = Read-Host "BranchCode override, blank to use template/reference"

    $args = @("template-to-xml", $template, $output)
    if (-not [string]::IsNullOrWhiteSpace($branchCode)) {
        $args += @("--branch-code", $branchCode.Trim())
    }
    Invoke-Converter $args
}

function Inspect-ShopWorkbook {
    $defaultShop = Get-DefaultShopWorkbook
    $shop = Resolve-UserPath (Read-PathValue "Shop workbook path" $defaultShop)
    Invoke-Converter @("inspect-shop", $shop)
}

function Convert-ShopToTemplate {
    Ensure-OutputDir
    $defaultShop = Get-DefaultShopWorkbook
    $defaultXml = Get-DefaultReferenceXml
    $shop = Resolve-UserPath (Read-PathValue "Shop workbook path" $defaultShop)
    $referenceXml = Resolve-UserPath (Read-PathValue "Reference Accurate XML path" $defaultXml)
    $output = Resolve-UserPath (Read-PathValue "Output template path" (Join-Path $WorkDir "shop_purchase-order_template.xlsx"))
    $pono = Read-Host "PONO / PO number, blank for manual later"
    $branchCode = Read-Host "BranchCode override, blank to use reference XML"

    $args = @("shop", $shop, "--reference-xml", $referenceXml, "--output", $output)
    if (-not [string]::IsNullOrWhiteSpace($pono)) {
        $args += @("--pono", $pono)
    }
    if (-not [string]::IsNullOrWhiteSpace($branchCode)) {
        $args += @("--branch-code", $branchCode.Trim())
    }
    Invoke-Converter $args
}

function Convert-ShopToPurchaseOrderXmls {
    Ensure-OutputDir
    $defaultShop = Get-DefaultShopWorkbook
    $defaultXml = Get-DefaultReferenceXml
    $shop = Resolve-UserPath (Read-PathValue "Shop workbook path" $defaultShop)
    $referenceXml = Resolve-UserPath (Read-PathValue "Reference Accurate XML path" $defaultXml)
    $purchaseTemplate = Resolve-UserPath (Read-PathValue "Purchase Order template path" (Join-Path $WorkDir "shop_purchase-order_template.xlsx"))
    $purchaseXml = Resolve-UserPath (Read-PathValue "Purchase Order XML path" (Join-Path $OutputDir "shop_purchase-order.xml"))
    $repurchaseTemplate = Resolve-UserPath (Read-PathValue "Repurchase Order template path" (Join-Path $WorkDir "shop_repurchase-order_template.xlsx"))
    $repurchaseXml = Resolve-UserPath (Read-PathValue "Repurchase Order XML path" (Join-Path $OutputDir "shop_repurchase-order.xml"))
    $pono = Read-Host "Purchase Order PONO"
    if ([string]::IsNullOrWhiteSpace($pono)) {
        throw "Purchase Order PONO is required for direct PO XML generation."
    }
    $suggestedRepurchasePono = Get-NextPono $pono
    $repurchasePono = Read-OptionalValue "Repurchase Order PONO" $suggestedRepurchasePono
    $branchCode = Read-Host "BranchCode override, blank to use reference XML"

    $args = @(
        "shop-po-xmls",
        $shop,
        "--reference-xml", $referenceXml,
        "--purchase-template", $purchaseTemplate,
        "--purchase-xml", $purchaseXml,
        "--purchase-pono", $pono,
        "--repurchase-template", $repurchaseTemplate,
        "--repurchase-xml", $repurchaseXml
    )
    if (-not [string]::IsNullOrWhiteSpace($repurchasePono)) {
        $args += @("--repurchase-pono", $repurchasePono)
    }
    if (-not [string]::IsNullOrWhiteSpace($branchCode)) {
        $args += @("--branch-code", $branchCode.Trim())
    }
    Invoke-Converter $args
}

function Convert-ShopToItemsXml {
    Ensure-OutputDir
    $defaultShop = Get-DefaultShopWorkbook
    $defaultItemXml = Join-Path $Root "item-reference.xml"
    if (-not (Test-Path -LiteralPath $defaultItemXml)) {
        $defaultItemXml = ""
    }

    $shop = Resolve-UserPath (Read-PathValue "Shop workbook path" $defaultShop)
    $itemReferenceXml = Resolve-UserPath (Read-PathValue "Item reference XML path" $defaultItemXml)
    $output = Resolve-UserPath (Read-PathValue "Output item XML path" (Join-Path $OutputDir "shop_items.xml"))
    $branchCode = Read-Host "BranchCode override, blank to use item reference XML"
    $templateItemNo = Read-Host "Template item number, blank for 1001"

    $args = @("shop-items", $shop, "--item-reference-xml", $itemReferenceXml, "--output", $output)
    if (-not [string]::IsNullOrWhiteSpace($branchCode)) {
        $args += @("--branch-code", $branchCode.Trim())
    }
    if (-not [string]::IsNullOrWhiteSpace($templateItemNo)) {
        $args += @("--template-item-no", $templateItemNo.Trim())
    }

    Invoke-Converter $args
}

function New-PonoTestFiles {
    Ensure-OutputDir
    $defaultShop = Get-DefaultShopWorkbook
    $defaultXml = Get-DefaultReferenceXml
    $shop = Resolve-UserPath (Read-PathValue "Shop workbook path" $defaultShop)
    $referenceXml = Resolve-UserPath (Read-PathValue "Reference Accurate XML path" $defaultXml)
    $branchCode = Read-Host "BranchCode override, blank to use reference XML"
    $numbers = @("", "1000", "1001")

    foreach ($pono in $numbers) {
        if ($pono) {
            $name = "test_pono_$pono"
        }
        else {
            $name = "test_blank_pono"
        }

        $template = Join-Path $WorkDir "$name`_template.xlsx"
        $xml = Join-Path $WorkDir "$name.xml"
        $args = @("shop", $shop, "--reference-xml", $referenceXml, "--output", $template)
        if ($pono) {
            $args += @("--pono", $pono)
        }
        if (-not [string]::IsNullOrWhiteSpace($branchCode)) {
            $args += @("--branch-code", $branchCode.Trim())
        }
        Invoke-Converter $args
        Invoke-Converter @("template-to-xml", $template, $xml)
    }
}

function Show-Menu {
    Clear-Host
    Write-Host "Accurate 5 Converter"
    Write-Host ""
    Write-Host "1. Accurate XML -> Excel template"
    Write-Host "2. Excel template -> Accurate XML"
    Write-Host "3. Inspect shop workbook"
    Write-Host "4. shop workbook -> Excel template"
    Write-Host "5. shop workbook -> Purchase Order XMLs"
    Write-Host "6. shop workbook -> Item XML"
    Write-Host "7. Generate PONO test XMLs: blank, 1000, 1001"
    Write-Host "0. Exit"
    Write-Host ""
}

do {
    Show-Menu
    $choice = Read-Host "Choose an option"
    Write-Host ""

    try {
        switch ($choice) {
            "1" { Convert-XmlToTemplate }
            "2" { Convert-TemplateToXml }
            "3" { Inspect-ShopWorkbook }
            "4" { Convert-ShopToTemplate }
            "5" { Convert-ShopToPurchaseOrderXmls }
            "6" { Convert-ShopToItemsXml }
            "7" { New-PonoTestFiles }
            "0" { break }
            default { Write-Host "Unknown option: $choice" }
        }
    }
    catch {
        Write-Host ""
        Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    }

    if ($choice -ne "0") {
        Write-Host ""
        Read-Host "Press Enter to return to the menu"
    }
} while ($choice -ne "0")
