<div align="center">
  <img src="icons/icon128.png" alt="Outlook UI Studio Logo" width="76" height="76" />
  <h1>Outlook UI Studio</h1>
  <p>
    <strong>A lightweight, purely visual browser extension to clean up and customize Outlook on the Web.</strong><br />
    Hide the top bar, far-left app rail, command ribbon, folder sidebar, ads, or pick any element — without touching your emails or account data.
  </p>

  <p>
    <a href="https://github.com/Abdulrhman02/outlook-ui-studio/releases/latest">
      <img src="https://img.shields.io/github/v/release/Abdulrhman02/outlook-ui-studio?style=for-the-badge&color=0078D4&label=Download%20Latest" alt="Download Latest Release" />
    </a>
    <a href="LICENSE">
      <img src="https://img.shields.io/badge/License-MIT-2ea44f?style=for-the-badge" alt="MIT License" />
    </a>
    <img src="https://img.shields.io/badge/Manifest-V3-5c2d91?style=for-the-badge" alt="Manifest V3" />
    <a href="https://github.com/Abdulrhman02/outlook-ui-studio/actions/workflows/ci.yml">
      <img src="https://img.shields.io/github/actions/workflow/status/Abdulrhman02/outlook-ui-studio/ci.yml?style=for-the-badge&label=Tests" alt="CI Tests" />
    </a>
  </p>
</div>

---

<p align="center">
  <img src="docs/preview.png" alt="Outlook UI Studio Before and After Preview" width="680" />
</p>

## Why Outlook UI Studio?

Outlook on the Web (`outlook.live.com`, `outlook.office.com`, `outlook.office365.com`, and `outlook.cloud.microsoft`) surrounds your inbox with a top suite bar, a far-left app rail (Mail, Calendar, People, To Do, Org Explorer), a multi-row ribbon, and promotional banners — often leaving only ~50% of the screen for your actual emails.

**Outlook UI Studio** gives you instant, non-destructive visual controls to declutter Outlook into the exact layout you prefer, and automatically collapses outer wrappers so your inbox and reading pane expand cleanly into the freed space.

## Features

### One-Click UI Region Toggles
Toggle any Outlook chrome or panel independently (changes apply live, no reload needed):
- **Top Bar (Suite Header)** — Waffle app launcher, Outlook header, search & profile strip
- **Far-Left App Sidebar (Left Rail)** — Narrow vertical bar with Mail, Calendar, People, To Do, OneDrive & Apps
- **Command Ribbon** — Full toolbar, or **Ribbon Tab Strip Only** (`File · Home · View · Help`) while keeping action buttons
- **Folder Sidebar** — Favorites, Inbox, Drafts, Sent, Deleted column (collapses the outer fixed-width wrapper & splitter cleanly)
- **Reading Pane** — Hide preview pane for a full-width message list
- **Ads & Upgrade Banners** — Right ad column, sponsored inbox rows, Microsoft 365 upsells
- **Top Bar Extra Icons** — Meet Now, Teams, OneNote, My Day, Copilot, Tips & Help (while preserving Settings & Profile)
- **Search Box** — Hide only the search input inside the top bar

### Quick Presets
| Preset | What it hides | Best for |
| --- | --- | --- |
| **Default** | Nothing (stock Outlook) | Instantly returning to vanilla Outlook |
| **Clean** | Left app rail, ribbon tabs, ads, top bar extras | Everyday clutter-free inbox |
| **Minimal** | Top bar, left app rail, ribbon tabs, ads + compact density | Maximum reading space with folders visible |
| **Zen Focus** | Top bar, left app rail, full ribbon, folder sidebar, ads | Distraction-free inbox + reading pane only |

### Play & Polish
- **Compact Density** — Tighter spacing in folder trees and message rows
- **Soft Rounded Panes** — Subtle rounded corners on workspace panels
- **Dim Sidebars Until Hovered** — Softly fades sidebars until your cursor approaches
- **Custom Folder Sidebar Width** — Resize the folder column smoothly (`160px – 360px`)
- **UI Zoom Scale** — Scale Outlook cleanly (`85% – 120%`)
- **Floating Quick Pill** — Unobtrusive corner button on Outlook so you can toggle bars even when the top bar is hidden

### Click-to-Hide Element Picker
Want to hide a specific button, org banner, or widget?
1. Click **Pick Element on Page** in the popup (or press `Alt+Shift+P`).
2. Hover over any element on Outlook.
3. Press `↑` / `↓` to expand to the parent container or shrink back to a child element.
4. Click to hide it — generates a resilient CSS selector (avoiding random Fluent UI hash classes) and lets you restore it anytime in 1 click.

## Download & Install

Works on **Google Chrome**, **Microsoft Edge**, **Brave**, **Arc**, **Vivaldi**, and **Opera**.

### Option 1: Download Ready-to-Use ZIP (Recommended)
1. Download the latest `outlook-ui-studio-v*.zip` from the [**Releases page**](https://github.com/Abdulrhman02/outlook-ui-studio/releases/latest).
2. Unzip the downloaded file into a folder you want to keep (e.g., `~/Extensions/outlook-ui-studio`).
3. Open your browser's extensions page:
   - Chrome / Brave / Arc / Vivaldi: `chrome://extensions`
   - Microsoft Edge: `edge://extensions`
4. Enable **Developer mode** (top-right toggle).
5. Click **Load unpacked** and select the unzipped `outlook-ui-studio` folder.
6. Open [Outlook Live](https://outlook.live.com) or [Outlook 365](https://outlook.office.com) and click the **Outlook UI Studio** icon in your toolbar!

### Option 2: Clone from Source
```bash
git clone https://github.com/Abdulrhman02/outlook-ui-studio.git
```
Then load the cloned `outlook-ui-studio` directory via **Load unpacked** in `chrome://extensions` or `edge://extensions`.

## Keyboard Shortcuts

| Shortcut | Action |
| --- | --- |
| `Alt+Shift+O` | Pause / resume all UI customizations instantly |
| `Alt+Shift+P` | Launch / cancel the Interactive Element Picker |
| `↑` / `↓` (in Picker) | Expand selection to parent / shrink back to child |
| `Esc` (in Picker) | Cancel Picker without hiding anything |

## Privacy & Safety

Outlook UI Studio is **100% client-side and purely visual**:
- **Minimal permissions**: Only requests `storage` (to sync your UI toggles across browser sessions) and host access strictly scoped to Outlook Web domains (`outlook.live.com`, `outlook.office.com`, `outlook.office365.com`, `outlook.cloud.microsoft`).
- **Zero data access**: Never reads email content, contacts, cookies, or auth tokens, and makes zero external network requests.
- **Non-destructive**: Only applies CSS rules and `data-oui-*` markers; toggling it off restores Outlook immediately.

## Architecture & Development

```text
outlook-ui-studio/
├── manifest.json          # Manifest V3 configuration
├── src/
│   ├── defaults.js        # Shared region metadata, defaults & presets
│   ├── classifier.js      # Hybrid semantic + geometry DOM region classifier & selector builder
│   ├── content.js         # Settings sync, MutationObserver, Element Picker & Floating Pill (Shadow DOM)
│   ├── content.css        # Non-destructive CSS rules keyed off html[data-oui-*]
│   ├── popup.html/css/js  # Extension toolbar popup UI
│   └── background.js      # Keyboard command handler
├── icons/                 # Extension icons (16, 32, 48, 128px)
├── tests/verify.mjs       # Zero-dependency Node test suite
└── scripts/package.sh     # Builds clean release ZIP in dist/
```

Run tests and build a release zip locally (requires Node.js 18+, zero npm dependencies):

```bash
npm test
npm run package
```

## Contributing

Issues, selector fixes, and pull requests are welcome! See [CONTRIBUTING.md](CONTRIBUTING.md) for details.

## License

Licensed under the [MIT License](LICENSE).
