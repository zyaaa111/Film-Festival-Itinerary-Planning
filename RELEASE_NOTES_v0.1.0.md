# v0.1.0 - Initial public release

This is the first public release of Film Festival Itinerary Planning.

## Highlights

- Reads official film festival schedule Excel files.
- Reads wishlist inputs from Excel or CSV.
- Supports manual travel tables and optional AMap route lookup.
- Plans weekend-only, no-leave, leave-assisted, and conservative itineraries.
- Checks cinema transfers, workday evening commutes, half-day leave boundaries, meal windows, late-night starts, and overnight screenings.
- Generates an offline HTML report with scenario navigation, transport drawers, unverified route tasks, and a companion XLSX report.

## Safety and privacy

- Real `.env` files are ignored.
- Generated `reports/` output is ignored.
- Route caches are ignored.
- Only `.env.example`, templates, examples, source code, tests, and documentation are intended for the public repository.

## Known limitations

- Ticket prices are not calculated unless future inputs provide price data.
- The tool does not handle ticket availability, sell-outs, or booking.
- Map results are planning references only and should be checked before travel.
- Without AMap or manual route details, some travel segments are marked as unverified default estimates.

## Quick start

```powershell
python -m pip install -r requirements.txt
Copy-Item .env.example .env
python .\film_festival_planner.py `
  --schedule-xlsx "path\to\festival_schedule.xlsx" `
  --wishlist ".\templates\wishlist_template.xlsx" `
  --year 2025 `
  --output-dir ".\reports"
```
