# Amazon Appliance Scraper (PowerShell)

This tool scrapes `amazon.com` appliance search results and exports:
- `.xlsx` (Excel workbook)
- `.csv` (backup/raw export)

## Built-in category/subcategory coverage
- Refrigerators
  - French Door
  - Side by Side
  - Top Mount
  - Bottom Mount
- Freezers
  - Upright
  - Chest
- Compact Refrigerators
- Wine and Beer Coolers/Beverage Centers
- Washers & Dryers
  - Washers
  - Dryers
  - Washer and Dryer Combos
- Ranges & Stoves
  - Electric Range
  - Gas Range
- Dishwashers
- Microwaves
  - Countertop
  - Over the Range
  - Microwave Drawer

## Output fields
For each model, the export includes:
- `Category`
- `Subcategory`
- `Product Type`
- `Brand`
- `Image`
- `Model`
- `Finish`
- `Capacity`
- `Retail Price`

It also includes `Product Name`, `Product URL`, `Search Query`, `Asin`, and ranking fields.

## Run
Run full built-in appliance catalog:

```powershell
powershell -ExecutionPolicy Bypass -File .\scrape_samsclub.ps1 -UseApplianceCatalog -MaxPages 1 -DelayMs 2000 -RetryCount 3
```

Recommended slower run to reduce anti-bot/captcha risk:

```powershell
powershell -ExecutionPolicy Bypass -File .\scrape_samsclub.ps1 -UseApplianceCatalog -MaxPages 1 -DelayMs 3000 -RetryCount 4
```

Custom single query mode:

```powershell
powershell -ExecutionPolicy Bypass -File .\scrape_samsclub.ps1 -Query "french door refrigerator" -MaxPages 2
```

## Notes
- Amazon may occasionally show captcha pages; increase delay and reduce page count if needed.
- In catalog mode, deduplication by `Asin` is enabled automatically.
