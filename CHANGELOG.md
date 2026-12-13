# Changelog

All notable changes to **Outlook UI Studio** are documented here.

## [1.0.0] - 2026-12-13

### Added
- **Manifest V3 extension** for `outlook.live.com`, `outlook.office.com`, `outlook.office365.com`, and `outlook.cloud.microsoft`
- **One-click UI region toggles**: Top Bar, Far-Left App Sidebar, Command Ribbon, Ribbon Tab Strip Only, Folder Sidebar, Reading Pane, Ads & Upgrade Banners, Top Bar Extra Icons, and Search Box
- **Resilient DOM Classifier** combining semantic attributes (`#O365_NavHeader`, `data-app-section`, ARIA roles) with geometry heuristics and outer-column wrapper unwrapping
- **4 Quick Presets**: Default, Clean, Minimal, and Zen Focus
- **Play & Polish controls**: Compact density, soft rounded panes, dim sidebars until hovered, custom folder width slider, and UI zoom scale
- **Interactive Element Picker** (`Alt+Shift+P`) with `↑`/`↓` parent/child selection stepping, resilient selector generation, and 1-click restore
- **Floating Quick Pill** rendered in isolated Shadow DOM + master toggle shortcut (`Alt+Shift+O`)
- Automated Node test suite (`npm test`) and release packaging script (`npm run package`)
