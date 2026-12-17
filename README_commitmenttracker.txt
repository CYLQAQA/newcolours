WEEKLY COMMITMENT TRACKER — GITHUB PAGES DEPLOYMENT

Deployment
1. Extract this ZIP and copy its contents into the root of the existing newcolours repository (keep the libs folder path).
2. Keep the repository's existing namematching.xlsx in the same folder as commitmenttracker.html. The tracker fetches it automatically. Check that this workbook contains only information approved for public hosting before publishing it.
3. Commit and push these files using your usual GitHub workflow. No changes to salesmerger.html or its export worker are required.
4. Open https://cylqaqa.github.io/newcolours/commitmenttracker.html after GitHub Pages publishes the commit.

Do not commit round SOP workbooks, sales exports, generated reports, local audit files or real customer samples. The ZIP does not include any of these. The current page needs to be served over HTTP(S), not opened as a local file, because the SKU reference and prompt are fetched from the repository.

Daily workflow
- Wait for the repository SKU reference to load; upload the current round SOP.
- Select one or more cumulative sales CSV or XLSX files and verify the report date and target mode.
- Generate report, review any warnings, and download Excel and checks if needed.
- The workbook has six columns (Company, Model Family, Committed Qty, Loaded Qty, Shortage, Excess Units) and one tab per commitment pool (HK, AU+CA, JP, and additional configured regions). The SOP controls scope, statuses, dates, company aliases, exact locations, model eligibility and committed quantities.
- The master reference uses the first worksheet with sku and en_name headers; pricing_sku is supported. Master mapping enriches sales but cannot expand SOP eligibility. Conflicting master keys are excluded from enrichment.
- CSV: accepts either the 16 original Callisto headers or all 21 Sales Merger headers (original 16 plus Model, Grade, Model Grade, Pricing SKU, Region), in any order. UTF-8 and BOM-marked UTF-16 are accepted. Identical rows are optionally removed within each raw 16-column CSV; audit records are retained. Disable this option if repeated identical rows are known to be legitimate. Processed 21-column CSVs are treated like processed XLSX: no within-file deduplication, and conflicting overlaps cannot use raw CSV snapshot supersession.
- XLSX: imports only Combined Sales and numbered continuation tabs, or a single worksheet with the original sales columns. Other audit tabs are ignored. The tracker does not deduplicate within processed XLSX files. A filtered workbook may omit eligible sales.
- Cross-file order overlap: identical original order-line multisets are counted once. Conflicts are excluded and audited unless complete raw CSV snapshots are explicitly enabled AND their filename timestamps are distinct and recognizable (YYYY-MM-DDTHHMMSS[.milliseconds]). Overlap conflicts involving any processed CSV or XLSX are always held for review. Reconciliation happens before status filtering. Avoid mixing overlapping filtered and raw exports.
- All processing is local to the browser. The optional Remember SOP button stores confidential contents in localStorage on the GitHub Pages origin. Use only on a trusted browser profile; other same-origin pages can access it. Clear SOP removes the saved copy. No automatic SOP persistence on first use.

New rounds
- Copy or download the SOP generation prompt from the page; attach the new commitment source and previous SOP privately in ChatGPT. Upload the resulting SOP to the tracker. No repo changes needed per round.
- Current contract: W-grade iPhone model families, complete-week targets by default; current-week sales count, AU and CA share one target per company/model family, physical-SIM eligibility remains unverified. AU+CA is the preferred Commitment region; keep exact AU and CA warehouse mappings distinct in Locations. Legacy SOPs with identical AU and CA targets are collapsed to one; a single AU or CA target is shared by both regions. Conflicting positive AU/CA quantities require a confirmed single AU+CA target. Excess Units = max(loaded - counted commitment, 0); shortage = max(counted commitment - loaded, 0). These are summed by company/model family/pool, not netted.
- Optional SOP worksheet Location Overrides (Company | Location | Count As Region | If No Commitment) supports confirmed company-specific round exceptions. Company names are canonical after alias mapping, and locations are exact. Default uses the preferred region if the model has a positive weekly commitment there, then the normal location region if that model has a positive weekly commitment there. Exclude drops orders without a preferred-region commitment. In every case, uncommitted models are excluded, not shown as zero-commitment rows. Legacy policy strings Default or Excess and Excess are treated as Default and Exclude respectively, with no uncommitted excess rows.

Files
commitmenttracker.html    Page
commitment-core.js        SOP parsing, commitment calculations, Excel export
sales-processing.js      Sales preparation (CSV / XLSX, reference enrichment, reconciliation)
commitment-ui.js         Page controls, preview, downloads
round-sop-prompt.txt      Public generic prompt, fetched automatically
libs/jszip.min.js         Bundled JSZip dependency with license notice

Validation
Browser-based regression tests passed with equivalent CSV, processed XLSX, duplicate CSV input, and synthetic status-conflict cases. A local test SKU reference fixture was used because the live binary master could not be fetched in the test environment. The actual GitHub Pages deployment and live reference still require a smoke test after publishing. The AU+CA update changes the tracker calculation, page and SOP prompt only; other repository tools are unaffected. The shared preparation code is implemented for this tracker; migrating the existing Sales Merger to it is a separate future change.
