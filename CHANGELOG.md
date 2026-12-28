# Changelog

Changes to the Google Sheets add-on and the Excel add-in. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased]

### Added
- `h3` field (the H3 v4 resolution-15 cell of the point, 15 lower-case hex digits; empty without a point) for
  `fields` in the custom functions, and a new last column, "H3 cell", in the geocode column job of the sidebar and
  the task pane. Cache keys changed, so answers cached before this are not reused without `h3`.
