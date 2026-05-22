# Changelog

All notable changes to this project will be documented in this file.

## [v0.1.0] - 2026-05-22

### Added

- Parse official film festival schedule workbooks and normalize screenings.
- Read wishlist inputs from XLSX or CSV, with priority and late-night preferences.
- Read optional manual travel data from XLSX or CSV.
- Support AMap geocoding and route lookup with caching and request limits.
- Generate weekend, no-leave, leave-assisted, and conservative itinerary plans.
- Include meal-window checks, workday evening commute checks, half-day leave checks, and unverified route warnings.
- Generate HTML, XLSX, and missed-film CSV reports.
- Provide Excel templates, CSV examples, `.env.example`, tests, and public project documentation.

### Notes

- Generated reports, route caches, and real `.env` files are intentionally ignored because they may contain personal planning data.
