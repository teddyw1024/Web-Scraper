<#
.SYNOPSIS
Scrape Amazon appliance products into CSV + Excel.

.DESCRIPTION
Scrapes amazon.com search result pages and exports appliance product records
with category/subcategory mapping and analysis fields.

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\scrape_samsclub.ps1 -UseApplianceCatalog

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\scrape_samsclub.ps1 -UseApplianceCatalog -MaxPages 2 -DelayMs 2500

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\scrape_samsclub.ps1 -Query "french door refrigerator" -MaxPages 2
#>
[CmdletBinding()]
param(
    [Parameter()]
    [string]$Query = "",

    [Parameter()]
    [switch]$UseApplianceCatalog,

    [Parameter()]
    [string]$OutputPath,

    [Parameter()]
    [string]$OutputCsvPath,

    [Parameter()]
    [int]$MaxPages = 1,

    [Parameter()]
    [int]$RetryCount = 3,

    [Parameter()]
    [int]$DelayMs = 2000,

    [switch]$DeduplicateByItemId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Web

function Get-SafeString {
    param([object]$Value)
    if ($null -eq $Value) {
        return ""
    }
    return ([string]$Value).Trim()
}

function Convert-ToNullableDouble {
    param([object]$Value)

    $text = Get-SafeString -Value $Value
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $null
    }

    $normalized = $text -replace "[^0-9.\-]", ""
    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return $null
    }

    $result = 0.0
    $styles = [System.Globalization.NumberStyles]::AllowLeadingSign -bor [System.Globalization.NumberStyles]::AllowDecimalPoint
    if ([double]::TryParse($normalized, $styles, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$result)) {
        return [double]$result
    }

    return $null
}

function Add-UniqueText {
    param(
        [System.Collections.Generic.List[string]]$List,
        [string]$Value
    )

    if ($null -eq $List) {
        return
    }

    $clean = Get-SafeString -Value $Value
    if ([string]::IsNullOrWhiteSpace($clean)) {
        return
    }

    foreach ($existing in $List) {
        if ($existing.Equals($clean, [System.StringComparison]::OrdinalIgnoreCase)) {
            return
        }
    }

    $List.Add($clean) | Out-Null
}

function Get-RegexCaptures {
    param(
        [AllowEmptyString()]
        [string]$Text,
        [string]$Pattern
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return @()
    }

    $matches = [regex]::Matches($Text, $Pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $results = New-Object System.Collections.Generic.List[string]

    foreach ($m in $matches) {
        if ($m.Groups.Count -gt 1) {
            Add-UniqueText -List $results -Value $m.Groups[1].Value
        }
        else {
            Add-UniqueText -List $results -Value $m.Value
        }
    }

    return $results.ToArray()
}

function Clean-TitleText {
    param([string]$Text)

    $decoded = [System.Net.WebUtility]::HtmlDecode((Get-SafeString -Value $Text))
    $clean = $decoded -replace '^Sponsored Ad -\s*', ''
    $clean = $clean -replace '<[^>]+>', ' '
    $clean = $clean -replace '[\u200B-\u200D\uFEFF]', ''
    $clean = $clean -replace '\s+', ' '
    $clean = $clean -replace '​', ''
    return $clean.Trim()
}

function Get-BrandFromName {
    param([string]$Name)

    $knownBrands = @(
        "GE Profile", "Samsung", "Whirlpool", "Frigidaire", "KitchenAid", "Electrolux", "Maytag", "Insignia",
        "Magic Chef", "Danby", "Kenmore", "Haier", "Hisense", "Amana", "Hotpoint", "Cafe", "Bosch",
        "Midea", "Avanti", "Galanz", "Viking", "ZLINE", "Thor", "LG", "GE"
    ) | Sort-Object Length -Descending

    foreach ($brand in $knownBrands) {
        if ($Name -match ("^(?i)" + [regex]::Escape($brand) + "\b")) {
            return $brand
        }
    }

    if ($Name -match "^(?<token>[A-Za-z0-9&\.\-]+)") {
        $token = Get-SafeString -Value $matches["token"]
        if ($token -match "\d") {
            return ""
        }
        return $token
    }

    return ""
}

function Get-ModelFromText {
    param([string]$Name)

    $models = New-Object System.Collections.Generic.List[string]
    $patterns = @(
        "\bModel(?:\s*Number)?\s*[:#]\s*((?=[A-Z0-9\-]*\d)[A-Z0-9\-]{3,})",
        "\bM\/N\s*[:#]?\s*((?=[A-Z0-9\-]*\d)[A-Z0-9\-]{3,})",
        "\b(?=[A-Z0-9\-]*\d)[A-Z][A-Z0-9\-]{4,}\b"
    )

    foreach ($pattern in $patterns) {
        $captures = @(Get-RegexCaptures -Text $Name -Pattern $pattern)
        foreach ($capture in $captures) {
            if ($capture -match "^(CU|FT|CF)$") {
                continue
            }
            Add-UniqueText -List $models -Value $capture
            if ($models.Count -ge 3) {
                break
            }
        }
    }

    if ($models.Count -eq 0) {
        return ""
    }

    return (($models | Select-Object -First 3) -join ", ")
}

function Get-FinishFromText {
    param([string]$Name)

    $finishKeywords = @(
        "Fingerprint Resistant Stainless Steel",
        "Black Stainless Steel",
        "Stainless Steel",
        "Monochrome Grey",
        "Matte Black",
        "Bespoke",
        "Slate",
        "Silver",
        "White",
        "Black"
    )

    $found = New-Object System.Collections.Generic.List[string]
    foreach ($keyword in $finishKeywords) {
        if ($Name -match ("(?i)\b" + [regex]::Escape($keyword) + "\b")) {
            Add-UniqueText -List $found -Value $keyword
        }
    }

    if ($found.Count -eq 0) {
        return ""
    }

    return (($found | Select-Object -First 3) -join ", ")
}

function Get-CapacityFromText {
    param([string]$Name)

    $cuft = @(Get-RegexCaptures -Text $Name -Pattern "\b(\d+(?:\.\d+)?)\s*(?:cu\.?\s*ft\.?|cubic\s*(?:foot|feet)|cf)\b")
    if ($cuft.Count -gt 0) {
        return ("{0} cu. ft." -f $cuft[0])
    }

    $canCapacity = @(Get-RegexCaptures -Text $Name -Pattern "\b(\d+)\s*(?:-| )?can\b")
    if ($canCapacity.Count -gt 0) {
        return ("{0} can" -f $canCapacity[0])
    }

    return ""
}

function Get-ApplianceCatalog {
    $catalog = @(
        [PSCustomObject]@{ Category = "Refrigerators"; Subcategory = "French Door"; ProductType = "French Door Refrigerator"; Query = "french door refrigerator"; IncludeKeywords = @("refrigerator", "french") },
        [PSCustomObject]@{ Category = "Refrigerators"; Subcategory = "Side by Side"; ProductType = "Side by Side Refrigerator"; Query = "side by side refrigerator"; IncludeKeywords = @("refrigerator", "side") },
        [PSCustomObject]@{ Category = "Refrigerators"; Subcategory = "Top Mount"; ProductType = "Top Mount Refrigerator"; Query = "top mount refrigerator"; IncludeKeywords = @("refrigerator", "top") },
        [PSCustomObject]@{ Category = "Refrigerators"; Subcategory = "Bottom Mount"; ProductType = "Bottom Mount Refrigerator"; Query = "bottom mount refrigerator"; IncludeKeywords = @("refrigerator", "bottom") },

        [PSCustomObject]@{ Category = "Freezers"; Subcategory = "Upright"; ProductType = "Upright Freezer"; Query = "upright freezer"; IncludeKeywords = @("freezer", "upright") },
        [PSCustomObject]@{ Category = "Freezers"; Subcategory = "Chest"; ProductType = "Chest Freezer"; Query = "chest freezer"; IncludeKeywords = @("freezer", "chest") },

        [PSCustomObject]@{ Category = "Compact Refrigerators"; Subcategory = ""; ProductType = "Compact Refrigerator"; Query = "compact refrigerator"; IncludeKeywords = @("compact", "fridge", "refrigerator") },
        [PSCustomObject]@{ Category = "Wine and Beer Coolers/Beverage Centers"; Subcategory = ""; ProductType = "Wine/Beer Cooler or Beverage Center"; Query = "wine cooler"; IncludeKeywords = @("wine", "cooler", "beverage") },
        [PSCustomObject]@{ Category = "Wine and Beer Coolers/Beverage Centers"; Subcategory = ""; ProductType = "Wine/Beer Cooler or Beverage Center"; Query = "beverage center"; IncludeKeywords = @("beverage", "cooler", "wine", "beer") },

        [PSCustomObject]@{ Category = "Washers & Dryers"; Subcategory = "Washers"; ProductType = "Washer"; Query = "washer"; IncludeKeywords = @("washer") },
        [PSCustomObject]@{ Category = "Washers & Dryers"; Subcategory = "Dryers"; ProductType = "Dryer"; Query = "dryer"; IncludeKeywords = @("dryer") },
        [PSCustomObject]@{ Category = "Washers & Dryers"; Subcategory = "Washer and Dryer Combos"; ProductType = "Washer/Dryer Combo"; Query = "washer dryer combo"; IncludeKeywords = @("washer", "dryer", "combo") },

        [PSCustomObject]@{ Category = "Ranges & Stoves"; Subcategory = "Electric Range"; ProductType = "Electric Range"; Query = "electric range"; IncludeKeywords = @("range", "stove", "electric") },
        [PSCustomObject]@{ Category = "Ranges & Stoves"; Subcategory = "Gas Range"; ProductType = "Gas Range"; Query = "gas range"; IncludeKeywords = @("range", "stove", "gas") },

        [PSCustomObject]@{ Category = "Dishwashers"; Subcategory = ""; ProductType = "Dishwasher"; Query = "dishwasher"; IncludeKeywords = @("dishwasher") },

        [PSCustomObject]@{ Category = "Microwaves"; Subcategory = "Countertop"; ProductType = "Countertop Microwave"; Query = "countertop microwave"; IncludeKeywords = @("microwave", "countertop") },
        [PSCustomObject]@{ Category = "Microwaves"; Subcategory = "Over the Range"; ProductType = "Over the Range Microwave"; Query = "over the range microwave"; IncludeKeywords = @("microwave", "over") },
        [PSCustomObject]@{ Category = "Microwaves"; Subcategory = "Microwave Drawer"; ProductType = "Microwave Drawer"; Query = "microwave drawer"; IncludeKeywords = @("microwave", "drawer") }
    )

    return $catalog
}

function Get-SearchPlans {
    param(
        [AllowEmptyString()]
        [string]$Query,
        [bool]$UseCatalog
    )

    if ($UseCatalog) {
        return (Get-ApplianceCatalog)
    }

    return @(
        [PSCustomObject]@{
            Category        = "Custom"
            Subcategory     = ""
            ProductType     = "Custom Search Result"
            Query           = $Query
            IncludeKeywords = @()
        }
    )
}

function Test-IsLikelyAppliance {
    param(
        [string]$Name,
        [object]$Plan
    )

    if ([string]::IsNullOrWhiteSpace($Name)) {
        return $false
    }

    $lower = $Name.ToLowerInvariant()
    $globalExcluded = @(
        "filter", "filters", "detergent", "cleaner", "soap", "kit", "part", "parts",
        "hose", "connector", "water line", "replacement", "tablet", "pods", "odor",
        "trim kit", "rack", "basket", "door bin", "shelf", "liner", "ice maker kit"
    )

    foreach ($term in $globalExcluded) {
        if ($lower.Contains($term)) {
            return $false
        }
    }

    if ($Plan.IncludeKeywords.Count -eq 0) {
        return $true
    }

    foreach ($keyword in $Plan.IncludeKeywords) {
        if ($lower.Contains($keyword.ToLowerInvariant())) {
            return $true
        }
    }

    return $false
}
function Get-AmazonSearchUrl {
    param(
        [string]$Query,
        [int]$Page
    )

    $encoded = [System.Uri]::EscapeDataString($Query)
    if ($Page -le 1) {
        return "https://www.amazon.com/s?k=$encoded"
    }

    return "https://www.amazon.com/s?k=$encoded&page=$Page&ref=sr_pg_$Page"
}

function Resolve-AmazonProductUrl {
    param([string]$Href)

    $cleanHref = [System.Net.WebUtility]::HtmlDecode((Get-SafeString -Value $Href))
    if ([string]::IsNullOrWhiteSpace($cleanHref)) {
        return ""
    }

    if ($cleanHref.StartsWith("http", [System.StringComparison]::OrdinalIgnoreCase)) {
        return $cleanHref
    }

    if ($cleanHref.StartsWith("/sspa/click", [System.StringComparison]::OrdinalIgnoreCase)) {
        try {
            $tempUri = [System.Uri]("https://www.amazon.com" + $cleanHref)
            $queryParams = [System.Web.HttpUtility]::ParseQueryString($tempUri.Query)
            $embedded = $queryParams["url"]
            if (-not [string]::IsNullOrWhiteSpace($embedded)) {
                $embeddedDecoded = [System.Net.WebUtility]::HtmlDecode($embedded)
                if ($embeddedDecoded.StartsWith("http", [System.StringComparison]::OrdinalIgnoreCase)) {
                    return $embeddedDecoded
                }
                if ($embeddedDecoded.StartsWith("/")) {
                    return ("https://www.amazon.com" + $embeddedDecoded)
                }
            }
        }
        catch {
            # Fall back to raw href.
        }
    }

    if ($cleanHref.StartsWith("/")) {
        return ("https://www.amazon.com" + $cleanHref)
    }

    return $cleanHref
}

function Get-AmazonSearchPage {
    param(
        [string]$Query,
        [int]$Page,
        [Microsoft.PowerShell.Commands.WebRequestSession]$WebSession,
        [hashtable]$Headers,
        [int]$RetryCount,
        [int]$DelayMs
    )

    $url = Get-AmazonSearchUrl -Query $Query -Page $Page

    for ($attempt = 1; $attempt -le $RetryCount; $attempt++) {
        if ($DelayMs -gt 0) {
            Start-Sleep -Milliseconds ($DelayMs + (Get-Random -Minimum 100 -Maximum 500))
        }

        try {
            $resp = Invoke-WebRequest -Uri $url -Headers $Headers -WebSession $WebSession -UseBasicParsing -MaximumRedirection 10
            $finalUri = $resp.BaseResponse.ResponseUri.AbsoluteUri
            $html = $resp.Content

            $isCaptcha = ($finalUri -match "validateCaptcha") -or ($html -match "Type the characters you see") -or ($html -match "/errors/validateCaptcha")
            if ($isCaptcha) {
                if ($attempt -eq $RetryCount) {
                    throw "Blocked by Amazon captcha for query '$Query' page $Page."
                }
                Start-Sleep -Seconds (2 * $attempt)
                continue
            }

            return @{
                RequestedUrl = $url
                FinalUrl     = $finalUri
                Html         = $html
            }
        }
        catch {
            if ($attempt -eq $RetryCount) {
                throw
            }
        }
    }

    throw "Failed to fetch Amazon query '$Query' page $Page."
}

function Get-AmazonPageItems {
    param([string]$Html)

    $startPattern = '<div(?=[^>]*data-component-type="s-search-result")(?=[^>]*data-asin="(?<asin>[A-Z0-9]{10})")[^>]*>'
    $starts = [regex]::Matches($Html, $startPattern)

    $items = New-Object System.Collections.Generic.List[object]
    $seen = @{}

    for ($i = 0; $i -lt $starts.Count; $i++) {
        $asin = $starts[$i].Groups["asin"].Value
        if ([string]::IsNullOrWhiteSpace($asin)) {
            continue
        }
        if ($seen.ContainsKey($asin)) {
            continue
        }
        $seen[$asin] = $true

        $start = $starts[$i].Index
        if ($i -lt ($starts.Count - 1)) {
            $end = $starts[$i + 1].Index
        }
        else {
            $end = [Math]::Min($start + 45000, $Html.Length)
        }

        $length = [Math]::Max(0, [Math]::Min(45000, ($end - $start)))
        if ($length -le 0) {
            continue
        }

        $snippet = $Html.Substring($start, $length)

        $title = ""
        $href = ""
        $titleMatch = [regex]::Match($snippet, '(?s)<a[^>]*class="[^"]*a-link-normal[^"]*a-text-normal[^"]*"[^>]*href="(?<href>[^"]+)"[^>]*>\s*<h2[^>]*aria-label="(?<title>[^"]+)"')
        if (-not $titleMatch.Success) {
            $titleMatch = [regex]::Match($snippet, '(?s)<h2[^>]*>\s*<a[^>]*href="(?<href>[^"]+)"[^>]*>.*?<span[^>]*>(?<title>.*?)</span>')
        }

        if ($titleMatch.Success) {
            $title = Clean-TitleText -Text $titleMatch.Groups["title"].Value
            $href = $titleMatch.Groups["href"].Value
        }

        if ([string]::IsNullOrWhiteSpace($title)) {
            continue
        }

        $imageUrl = ""
        $imgMatch = [regex]::Match($snippet, '<img[^>]+class="[^"]*s-image[^"]*"[^>]+src="(?<img>[^"]+)"')
        if ($imgMatch.Success) {
            $imageUrl = [System.Net.WebUtility]::HtmlDecode($imgMatch.Groups["img"].Value)
        }

        $priceText = ""
        $price = $null
        $priceMatch = [regex]::Match($snippet, '<span class="a-offscreen">\$(?<p>[0-9,]+(?:\.[0-9]{2})?)</span>')
        if ($priceMatch.Success) {
            $priceText = ('$' + $priceMatch.Groups["p"].Value)
            $price = Convert-ToNullableDouble -Value $priceMatch.Groups["p"].Value
        }

        $items.Add([PSCustomObject]@{
                Asin      = $asin
                Name      = $title
                ProductUrl = (Resolve-AmazonProductUrl -Href $href)
                ImageUrl  = $imageUrl
                RetailPrice = $price
                RetailPriceText = $priceText
            }) | Out-Null
    }

    return $items.ToArray()
}

function Convert-AmazonItemsToRows {
    param(
        [object[]]$AmazonItems,
        [object]$Plan,
        [int]$Page,
        [int]$GlobalRankStart
    )

    $rows = New-Object System.Collections.Generic.List[object]
    $rankOnPage = 0

    foreach ($item in $AmazonItems) {
        $name = Get-SafeString -Value $item.Name
        if ([string]::IsNullOrWhiteSpace($name)) {
            continue
        }

        if (-not (Test-IsLikelyAppliance -Name $name -Plan $Plan)) {
            continue
        }

        $rankOnPage++
        $globalRank = $GlobalRankStart + $rankOnPage

        $brand = Get-BrandFromName -Name $name
        $model = Get-ModelFromText -Name $name
        $finish = Get-FinishFromText -Name $name
        $capacity = Get-CapacityFromText -Name $name

        $rows.Add([PSCustomObject][ordered]@{
                Category            = $Plan.Category
                Subcategory         = $Plan.Subcategory
                "Product Type"      = $Plan.ProductType
                Brand               = $brand
                Image               = (Get-SafeString -Value $item.ImageUrl)
                Model               = $model
                Finish              = $finish
                Capacity            = $capacity
                "Retail Price"      = $item.RetailPrice
                "Retail Price Text" = (Get-SafeString -Value $item.RetailPriceText)
                "Product Name"      = $name
                "Product URL"       = (Get-SafeString -Value $item.ProductUrl)
                "Search Query"      = $Plan.Query
                Asin                = (Get-SafeString -Value $item.Asin)
                Page                = $Page
                RankOnPage          = $rankOnPage
                GlobalRank          = $globalRank
                ScrapeDateUtc       = [DateTime]::UtcNow.ToString("yyyy-MM-dd HH:mm:ss")
            }) | Out-Null
    }

    return $rows.ToArray()
}

function Export-RecordsToExcel {
    param(
        [object[]]$Records,
        [object[]]$CatalogPlans,
        [string]$OutputPath
    )

    if ($Records.Count -eq 0) {
        throw "No records to write."
    }

    $excel = $null
    $workbook = $null
    $sheet = $null
    $guideSheet = $null

    try {
        try {
            $excel = New-Object -ComObject Excel.Application
        }
        catch {
            Write-Warning "Excel COM object is not available. CSV export will still be generated."
            return $false
        }

        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Add()

        $sheet = $workbook.Worksheets.Item(1)
        $sheet.Name = "Products"

        $headers = @($Records[0].PSObject.Properties.Name)
        $rowCount = $Records.Count + 1
        $colCount = $headers.Count

        for ([int]$c = 0; $c -lt [int]$colCount; $c++) {
            $sheet.Cells.Item(1, $c + 1) = $headers[$c]
        }
        for ([int]$r = 0; $r -lt [int]$Records.Count; $r++) {
            $record = $Records[$r]
            for ([int]$c = 0; $c -lt [int]$colCount; $c++) {
                $header = $headers[$c]
                $value = $record.PSObject.Properties[$header].Value
                if ($null -eq $value) {
                    $sheet.Cells.Item($r + 2, $c + 1) = ""
                }
                else {
                    $sheet.Cells.Item($r + 2, $c + 1) = $value
                }
            }
        }

        $startCell = $sheet.Cells.Item(1, 1)
        $endCell = $sheet.Cells.Item($rowCount, $colCount)
        $dataRange = $sheet.Range($startCell, $endCell)
        $dataRange.AutoFilter() | Out-Null

        $headerRange = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item(1, $colCount))
        $headerRange.Font.Bold = $true
        $headerRange.Interior.Color = 14737632

        $excel.ActiveWindow.SplitRow = 1
        $excel.ActiveWindow.FreezePanes = $true

        $retailPriceCol = [Array]::IndexOf($headers, "Retail Price") + 1
        if ($retailPriceCol -gt 0) {
            $sheet.Range($sheet.Cells.Item(2, $retailPriceCol), $sheet.Cells.Item($rowCount, $retailPriceCol)).NumberFormat = "$#,##0.00"
        }

        foreach ($coreCol in @("Category", "Subcategory", "Product Type", "Brand", "Model", "Finish", "Capacity", "Retail Price")) {
            $idx = [Array]::IndexOf($headers, $coreCol) + 1
            if ($idx -gt 0) {
                $range = $sheet.Range($sheet.Cells.Item(1, $idx), $sheet.Cells.Item($rowCount, $idx))
                $range.Interior.Color = 13434879
            }
        }

        $sheet.Cells.EntireColumn.AutoFit() | Out-Null

        try {
            $table = $sheet.ListObjects.Add(1, $dataRange, $null, 1)
            $table.Name = "ProductsTable"
            $table.TableStyle = "TableStyleMedium2"
        }
        catch {
            # Continue even if table styling fails.
        }

        $guideSheet = $workbook.Worksheets.Add()
        $guideSheet.Name = "CategoryGuide"
        $guideHeaders = @("Category", "Subcategory", "Product Type", "Search Query")
        for ($c = 0; $c -lt $guideHeaders.Count; $c++) {
            $guideSheet.Cells.Item(1, $c + 1) = $guideHeaders[$c]
        }
        $guideSheet.Range($guideSheet.Cells.Item(1, 1), $guideSheet.Cells.Item(1, $guideHeaders.Count)).Font.Bold = $true

        $row = 2
        foreach ($plan in $CatalogPlans) {
            $guideSheet.Cells.Item($row, 1) = $plan.Category
            $guideSheet.Cells.Item($row, 2) = $plan.Subcategory
            $guideSheet.Cells.Item($row, 3) = $plan.ProductType
            $guideSheet.Cells.Item($row, 4) = $plan.Query
            $row++
        }
        $guideSheet.Cells.EntireColumn.AutoFit() | Out-Null

        $resolvedPath = [System.IO.Path]::GetFullPath($OutputPath)
        $directory = [System.IO.Path]::GetDirectoryName($resolvedPath)
        if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path $directory)) {
            New-Item -Path $directory -ItemType Directory -Force | Out-Null
        }
        if (Test-Path $resolvedPath) {
            Remove-Item -Path $resolvedPath -Force
        }

        # 51 = .xlsx
        $workbook.SaveAs($resolvedPath, 51)
        $workbook.Close($true)
        $excel.Quit()
        return $true
    }
    finally {
        foreach ($obj in @($guideSheet, $sheet, $workbook, $excel)) {
            if ($null -ne $obj) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj)
            }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
try {
    $useCatalog = $UseApplianceCatalog.IsPresent -or [string]::IsNullOrWhiteSpace($Query)

    $plans = @(Get-SearchPlans -Query $Query -UseCatalog $useCatalog)
    if ($plans.Count -eq 0) {
        throw "No search plans available."
    }

    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    if ($useCatalog) {
        $safeLabel = "amazon_appliance_catalog"
    }
    else {
        $safeLabel = (("amazon_" + $Query.ToLowerInvariant()) -replace "[^a-z0-9]+", "_").Trim("_")
    }
    if ([string]::IsNullOrWhiteSpace($safeLabel)) {
        $safeLabel = "amazon_search"
    }

    if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        $OutputPath = Join-Path -Path (Get-Location) -ChildPath "${safeLabel}_${timestamp}.xlsx"
    }
    elseif ([string]::IsNullOrWhiteSpace([System.IO.Path]::GetExtension($OutputPath))) {
        $OutputPath = "$OutputPath.xlsx"
    }

    if ([string]::IsNullOrWhiteSpace($OutputCsvPath)) {
        $OutputCsvPath = [System.IO.Path]::ChangeExtension($OutputPath, ".csv")
    }

    $headers = @{
        "User-Agent"      = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
        "Accept-Language" = "en-US,en;q=0.9"
        "Accept"          = "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8"
        "Referer"         = "https://www.amazon.com/"
    }

    $session = New-Object Microsoft.PowerShell.Commands.WebRequestSession

    $allRows = New-Object System.Collections.Generic.List[object]
    $globalRankStart = 0
    $failedNotes = New-Object System.Collections.Generic.List[string]

    if ($useCatalog) {
        Write-Host "Mode: Amazon Appliance Catalog"
    }
    else {
        Write-Host "Mode: Amazon Custom Query"
    }
    Write-Host ("Search plans: {0}" -f $plans.Count)

    if ($MaxPages -le 0) {
        $maxPagesPerPlan = 1
    }
    else {
        $maxPagesPerPlan = $MaxPages
    }

    $planIndex = 0
    foreach ($plan in $plans) {
        $planIndex++
        if ([string]::IsNullOrWhiteSpace($plan.Subcategory)) {
            $label = $plan.Category
        }
        else {
            $label = "$($plan.Category) > $($plan.Subcategory)"
        }

        Write-Host ""
        Write-Host ("[{0}/{1}] {2} | query: {3}" -f $planIndex, $plans.Count, $label, $plan.Query)

        for ($page = 1; $page -le $maxPagesPerPlan; $page++) {
            try {
                $pageData = Get-AmazonSearchPage -Query $plan.Query -Page $page -WebSession $session -Headers $headers -RetryCount $RetryCount -DelayMs $DelayMs
                $amazonItems = @(Get-AmazonPageItems -Html $pageData.Html)
                if ($amazonItems.Count -eq 0) {
                    Write-Warning ("No products parsed on page {0}." -f $page)
                    continue
                }

                $rows = Convert-AmazonItemsToRows -AmazonItems $amazonItems -Plan $plan -Page $page -GlobalRankStart $globalRankStart
                foreach ($row in $rows) {
                    $allRows.Add($row) | Out-Null
                }
                $globalRankStart += $rows.Count
                Write-Host ("Page {0} scraped: {1} products" -f $page, $rows.Count)
            }
            catch {
                Write-Warning ("Page {0} failed: {1}" -f $page, $_.Exception.Message)
                $failedNotes.Add(("{0} page {1}: {2}" -f $label, $page, $_.Exception.Message)) | Out-Null
            }
        }
    }

    $records = $allRows.ToArray()
    $shouldDedupe = $DeduplicateByItemId.IsPresent -or $useCatalog
    if ($shouldDedupe -and $records.Count -gt 0) {
        $records = $records |
            Sort-Object GlobalRank |
            Group-Object Asin |
            ForEach-Object { $_.Group[0] }
    }

    if ($records.Count -eq 0) {
        throw "No products were extracted."
    }

    $csvResolvedPath = [System.IO.Path]::GetFullPath($OutputCsvPath)
    $csvDir = [System.IO.Path]::GetDirectoryName($csvResolvedPath)
    if (-not [string]::IsNullOrWhiteSpace($csvDir) -and -not (Test-Path $csvDir)) {
        New-Item -Path $csvDir -ItemType Directory -Force | Out-Null
    }
    if (Test-Path $csvResolvedPath) {
        Remove-Item -Path $csvResolvedPath -Force
    }

    $records | Export-Csv -Path $csvResolvedPath -NoTypeInformation -Encoding UTF8
    $excelCreated = Export-RecordsToExcel -Records $records -CatalogPlans (Get-ApplianceCatalog) -OutputPath $OutputPath

    Write-Host ""
    Write-Host ("Products exported: {0}" -f $records.Count)
    Write-Host ("CSV:  {0}" -f $csvResolvedPath)
    if ($excelCreated) {
        Write-Host ("XLSX: {0}" -f ([System.IO.Path]::GetFullPath($OutputPath)))
    }
    else {
        Write-Warning "Excel output not generated because Excel COM is unavailable."
    }

    if ($failedNotes.Count -gt 0) {
        Write-Warning ("Partial scrape warnings: {0}" -f $failedNotes.Count)
        foreach ($note in ($failedNotes | Select-Object -First 20)) {
            Write-Warning $note
        }
        if ($failedNotes.Count -gt 20) {
            Write-Warning "Additional warnings omitted."
        }
        Write-Warning "If needed, rerun with slower pacing, e.g. -DelayMs 3000"
    }
}
catch {
    Write-Error ("Scrape failed: {0}" -f $_.Exception.Message)
    exit 1
}
