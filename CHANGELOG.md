# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

## [1.0.0] - 2026-11-26

First public release.

### Added
- Reads `.xlsx` / `.xlsm` / `.csv` (comma, semicolon or tab separated) of any size, streamed to disk, with an instant preview.
- Detects every distinct way the date and time are written and lets you confirm the day/month/year order for each.
- Writes every timestamp as `DD-MM-YYYY HH:mm:ss`, sorted, with tag values stored as real numbers (limit values such as `>400` keep the number); output as Excel or CSV.
- Duplicate timestamps are moved to separate files instead of being lost; identical repeats are merged; unreadable rows are listed.

### Changed (from the development version)
- Default port is now 8766 (so it can run next to the Tag Extractor) and the next 19 ports are tried if it is busy; added `--port` and `--no-browser`.
- Requests whose `Host` / `Origin` is not the local address are rejected.

