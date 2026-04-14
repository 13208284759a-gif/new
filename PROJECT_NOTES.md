# Recruitment Dashboard Notes

## Current Data Source

- The dashboard reads from the local Excel file in this folder.
- Current file in use: `招聘汇报表格汇总 (1).xlsx`
- The app should keep using the same Excel file instead of relying on newly duplicated filenames.
- `server.js` reads the workbook dynamically each time the page refreshes.

## Current Page Structure

- `Overview`
  - Shows the four merged regions: East, South, West, North.
  - Region cards are the entry point into the detail flow.
- `Region Detail`
  - Shows region summary, metrics, status distribution, recruiting progress cards.
  - Keeps recruiting-process information only.
  - Should stay relatively clean and not absorb roster-heavy content.
- `Regional Manager Subpage`
  - Opened by clicking the `大区经理` metric card inside region detail.
  - Shows roster information for regional managers.
- `District Manager Subpage`
  - Opened by clicking the `地区经理` metric card inside region detail.
  - Shows roster information for district managers.
- `Specialist Subpage`
  - Opened by clicking a specific district-manager row inside the district-manager subpage.
  - Shows the specialists managed by that district manager and the hospitals each specialist covers.

## Roster Placement Rules

- Roster information should live in subpages, not inside the main region detail page.
- Regional manager roster can use richer grouped cards.
- District manager roster should stay lightweight and scan-friendly.
- District manager roster is grouped by `大区` first, then shows the managers/territories inside each group.

## Current Display Rules

- Empty regional-manager positions should display the manager name as `待招`.
- District-manager rows should stay compact.
- District-manager subpage currently emphasizes:
  - manager name
  - responsible territory
  - grouped by parent `大区`
- Specialist subpage should:
  - keep `地区经理 -> 专员 -> 医院` hierarchy clear
  - show vacant specialists as `待招`
  - avoid flattening repeated hospital-detail rows directly into the page

## Data Interpretation Rules

- Recruiting progress in the region detail page is based on:
  - sheet `创新药销售管理岗`
  - department `创新药销售部`
  - levels `大区经理` and `地区经理`
- Summary metrics are based on:
  - sheet `创新药销售招聘汇总`
- Roster-based manager pages are based on:
  - sheet `花名册表`
- Specialist drill-down is based on:
  - sheet `专员`
  - aggregated by `区域 / 大区 / 地区 / 地区经理 / 专员 / 医院`

## Interaction Rules

- Auto-refresh should not kick the user out of the current subpage.
- If the user is on a manager subpage, refresh should keep them there.
- Back button behavior:
  - from regional/district manager subpage -> back to region detail
  - from specialist subpage -> back to district manager subpage
  - from region detail -> back to overview

## Visual Direction

- The UI should avoid harsh high contrast and avoid ugly yellow-orange dominance.
- Current direction is softer and more executive-report-like:
  - muted blue-gray + warm off-white
  - readable but not aggressive contrast
- If visuals are adjusted later:
  - preserve readability first
  - keep hierarchy clean
  - avoid overly noisy colors

## User Preferences Captured So Far

- Dynamic data is required.
- Local Excel is acceptable as the current dynamic source.
- Main detail pages should not become cluttered.
- New information modules should often become subpages instead of being squeezed into one page.
- District-manager information should be concise and easy to scan.
