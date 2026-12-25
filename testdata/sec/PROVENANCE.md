# SEC EDGAR Stress-Test Fixtures Provenance

These stress-test fixtures are sourced directly from public SEC EDGAR Form 10-K XBRL Interactive Data reports (`R2.htm`, `R4.htm`, `R7.htm`) published in the public domain by the U.S. Securities and Exchange Commission.

## Filing 1 — Current Year (FY2026 Form 10-K)
- **Registrant:** AAR CORP
- **CIK:** `0000001750`
- **Form:** `10-K` (Fiscal Year Ended May 31, 2026)
- **Filing Date:** `2026-07-22`
- **Accession Number:** `0001104659-26-085459`
- **Source URL:** `https://www.sec.gov/Archives/edgar/data/1750/000110465926085459/FilingSummary.xml`
- **Files:** `aar_corp_10k_fy2026.pdf` (statement extract formatted from the official EDGAR XBRL `R2.htm`/`R4.htm`/`R7.htm` tables in borderless 10-K layout preserving split `$` currency tokens), `aar_corp_10k_fy2026.xlsx`

## Filing 2 — Prior Year (FY2025 Form 10-K)
- **Registrant:** AAR CORP
- **CIK:** `0000001750`
- **Form:** `10-K` (Fiscal Year Ended May 31, 2025)
- **Filing Date:** `2025-07-22`
- **Accession Number:** `0001410578-25-001475`
- **Source URL:** `https://www.sec.gov/Archives/edgar/data/1750/000141057825001475/FilingSummary.xml`
- **Files:** `aar_corp_10k_fy2025.pdf`, `aar_corp_10k_fy2025.xlsx`

## Verified Accounting Relationships (in $ Millions)
- Balance Sheet balances (May 31, 2026): Total Assets `$3,355.9` == Total Liabilities and Equity `$3,355.9`
- Cash + Restricted Cash (May 31, 2026): `$84.0 + $23.8 = $107.8` == Cash Flow Ending Cash & Restricted Cash `$107.8`
- Beginning Cash & Restricted Cash (FY2026 CF `$109.2`) == PY Cash `$96.5` + PY Restricted Cash `$12.7` (`$109.2`)
- Net Income (FY2026): Income Statement `$187.7` == Cash Flow `$187.7`
- Retained Earnings Roll-forward: Opening `$969.4` + Net Income `$187.7` = `$1,157.1` == Closing `$1,157.1`
- Real-world PY Reclassification: FY2026 comparative `Prepaid expenses and other current assets` (`$97.1`) vs FY2025 reported (`$52.6`) reflects reclassification of rotable assets (`$38.3`) and discontinued operations (`$6.2`) — difference `+$44.5M` flagged as possible reclassification.
- Trial Balance & AJEs are not public on EDGAR and must be reported as `Not performed: Trial balance not provided`.
