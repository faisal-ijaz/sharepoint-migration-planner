# SharePoint Migration Planner

[![License: AGPL v3](https://img.shields.io/badge/License-AGPL_v3-blue.svg)](https://www.gnu.org/licenses/agpl-3.0)
[![Single File](https://img.shields.io/badge/Build-Single_HTML_file-brightgreen.svg)](#)
[![No Server](https://img.shields.io/badge/Runtime-100%25_client--side-brightgreen.svg)](#)

> **Plan your SharePoint Online migration in minutes.**
> Import an inventory, visualize folder structure, map every source
> folder to a destination site, assign security, and ship a standalone
> workbook your whole team can open.

**[▶ Try it live](https://faisal-ijaz.github.io/sharepoint-migration-planner/)** · **[⬇ Download](https://github.com/faisal-ijaz/sharepoint-migration-planner/raw/main/workbook-generator.html)** · **[🪟 Windows inventory script](tools/Get-FolderInventory.ps1)**

![Landing page](screenshots/01-landing.jpg)

---

## Why this exists

Planning a SharePoint Online migration from file shares is mostly a
spreadsheet and whiteboard exercise:

- Where does each folder go? Hub, team, or channel?
- Which security groups get what permission?
- Does any path hit SharePoint's 400-character URL limit?
- Any folder over 100,000 items that needs to be split?
- Which folders are migrate / archive / delete?

This tool replaces the spreadsheet + whiteboard with a single HTML file
that runs in your browser. No install, no backend, no account, no
telemetry. Drop a CSV or XLSX inventory in, drag folders to destination
sites, export a standalone workbook that captures every decision.

The generated workbook is also a single HTML file you can email to IT,
hand to a steering committee, or pin to a SharePoint page — it keeps
working offline, forever.

---

## Try it in 60 seconds

1. **[Try it live](https://faisal-ijaz.github.io/sharepoint-migration-planner/)** in your browser (no download).
2. Click **"Try with sample data"** on the landing page.
3. Explore the bento home view: 42 TB enterprise sample inventory with mapping-progress ring, inventory totals, size distribution, pre-migration flags, and top folders by size.
4. Switch between Home / Treemap / List / Sitemap views via the Source panel tabs.
5. Click **+ Add Site** in the Destination panel → create a Hub, Team sites, and Private channels (full three-privacy support: Standard / Private / Shared).
6. Double-click any source folder → map it to a destination site + library.
7. Click **Generate HTML** → download a standalone workbook with everything baked in.

![Home dashboard](screenshots/02-home-view.jpg)

![Treemap view](screenshots/03-treemap.jpg)

---

## What's in the box

- **Four source views** of your folder tree:
  - **Home** — bento dashboard: mapping progress ring, inventory totals, size distribution, pre-migration flags, top folders, recent activity
  - **Treemap** — block-size proportional to folder size; click to zoom
  - **List** — expandable tree with search
  - **Sitemap** — D3 hierarchical layout, pan + zoom, configurable depth
- **Destination builder**:
  - Hub + Team + Channel + External sites
  - **Private channels** with full Standard / Private / Shared privacy support (lock-badge in Teams view)
  - Document libraries per site
  - Security groups + permission assignments
- **Folder → site mapping**:
  - Double-click any source folder → Migrate/Archive/Delete + site picker
  - Create new sites inline from inside the mapping modal
  - Ancestor-coverage accounting (parent mapped → children inherit)
  - Conflict detection on overlapping mappings
- **Exports** (CSV, formula-injection-safe):
  - Folder Mapping, Site Report, Site Security, Library Security, Security Groups
- **Standalone HTML workbook**:
  - Self-contained output, no network calls, embedded user data
  - Choose which views to include (Home / Treemap / List / Sitemap)
  - Clients open it offline, forever

---

## Getting your data in

### Option A — PowerShell inventory script (Windows)

**[tools/Get-FolderInventory.ps1](tools/Get-FolderInventory.ps1)** — PowerShell 5.1+ or 7+. Scans local or UNC paths and emits a CSV the generator reads natively.

```powershell
# Scan a UNC share
.\tools\Get-FolderInventory.ps1 -Path \\server\share\Dept -OutputPath dept.csv

# Multiple roots in one pass
.\tools\Get-FolderInventory.ps1 `
    -Path \\server\share\DeptA, \\server\share\DeptB `
    -OutputPath shares.csv

# Shallow scan, skip ACL lookup for speed
.\tools\Get-FolderInventory.ps1 -Path C:\Data -MaxDepth 2 -SkipOwner
```

Full param help: `Get-Help .\tools\Get-FolderInventory.ps1 -Full`

### Option B — Drag a folder straight in

Drag any folder from Finder / Explorer onto the drop zone. The browser's `FileSystemDirectoryEntry` API walks the tree client-side. Great for ad-hoc exploration of a local folder; slower on very large file shares.

### Option C — Bring your own CSV

The generator consumes any CSV with these columns (all optional except `FullPath`, case-insensitive):

| Column | What it is |
| --- | --- |
| `FullPath` | **Required.** Absolute folder path (UNC or local). |
| `Name` | Last path segment. Auto-derived from `FullPath` if omitted. |
| `Depth` | Numeric depth (root = 0). |
| `SizeBytes` | Recursive sum of file sizes under this folder, in bytes. |
| `Files` | Recursive file count. |
| `Folders` | Recursive subfolder count. |
| `Modified`, `Created`, `Accessed` | Timestamps, `yyyy-MM-dd HH:mm:ss`. |
| `Owner` | ACL owner, e.g. `DOMAIN\user`. |

XLSX and JSON work the same way. JSON can also be an exported workbook from a prior session — just drop it back in and the generator restores your mapping state.

---

## Architecture (the short version)

**One HTML file. ~12,000 lines. No build step.**

- **Head** — CSP (`connect-src 'none'`), three pinned CDN scripts with SRI, inline `<style>`
- **Body** — SVG sprite sheet, source + destination panels, modals, help system
- **Script** — IIFE-wrapped main app, then `getStandaloneTemplate()` which emits an identically-structured but data-frozen standalone HTML on export

**Runtime deps (CDN, pinned):**

- [D3.js](https://d3js.org/) 7.8.5 — treemap, tree, sitemap layouts (ISC)
- [PapaParse](https://www.papaparse.com/) 5.4.1 — CSV parsing (MIT)
- [SheetJS](https://sheetjs.com/) 0.18.5 community edition — XLSX reading (Apache 2.0)

That's it. The HTML file IS the build artifact.

---

## Privacy + trust model

- **Zero network calls at runtime.** CSP pins `connect-src 'none'`. The only outbound requests are the three CDN `<script>` fetches at page load.
- **No telemetry.** No analytics, no beacons, no "home phone".
- **No accounts.** Nothing to sign up for.
- **Your data stays on your machine.** Inventories, mappings, exports — all browser-local.
- **The generated workbook** carries your inventory data unmodified but every render HTML-escapes it. Formula-injection-safe CSV export. Pinned SRI prevents CDN tampering.

---

## Development

Fork, edit the single HTML file in your editor of choice, open it in a browser, iterate. No build step, no transpilation, no bundler. Vanilla ES2020+ JS. Vanilla CSS. Modern browsers only (Chromium, Firefox, Safari — anything from the last 2 years).

If you want to add tests, the parent project (private, internal) runs Playwright + Vitest. Happy to accept test contributions under AGPL v3; open an issue first so we can align on the test harness.

---

## Disclaimers

### No warranty

This software is provided **"AS IS", without warranty of any kind**,
express or implied, including but not limited to the warranties of
merchantability, fitness for a particular purpose, and non-infringement.
In no event shall the author or copyright holders be liable for any
claim, damages, or other liability, whether in an action of contract,
tort, or otherwise, arising from, out of, or in connection with the
software or the use or other dealings in the software.

If this tool mis-plans your migration, over-allocates storage, under-sizes
a site, triggers a SharePoint quota issue, mis-assigns a security group,
or produces a workbook that ends up being wrong — **you bear all risk and
responsibility**. Verify every output before acting on it.

### No support

This is an unsupported open-source release. There is **no helpdesk, no
SLA, no guarantee of bug fixes, no commitment to backwards compatibility,
and no obligation to respond to issues or pull requests**. Issues may be
read, triaged, or ignored entirely at the maintainer's discretion. PRs
may be reviewed, requested-changes, or closed without comment.

If you need commercial support, SLA-backed maintenance, dual-licensing,
or guaranteed response times, that's outside the OSS release — connect
with [Faisal Ijaz](https://www.linkedin.com/in/faisal-ijaz-a8630832/) on
LinkedIn to discuss a paid arrangement.

### No AI training

The source code, documentation, screenshots, and any derivative works
in this repository are **not licensed for use as training data for any
machine-learning model, large language model, foundation model, embedding
model, or other AI system**, whether commercial, academic, personal, or
otherwise, and whether for fine-tuning, pretraining, instruction tuning,
RLHF, distillation, synthetic-data generation, evaluation, or any related
purpose.

This opt-out applies **in addition to and notwithstanding** the AGPL v3
license terms. The AGPL grants you rights to use, modify, and redistribute
this software; it does **not** grant permission to ingest it into an AI
training corpus. Any such use requires a separate written license from
the copyright holder. Message [Faisal Ijaz](https://www.linkedin.com/in/faisal-ijaz-a8630832/)
on LinkedIn for licensing inquiries.

A `robots.txt` at the repo root signals this preference to major AI
crawlers (GPTBot, ClaudeBot, Google-Extended, PerplexityBot, CCBot,
Bytespider, Amazonbot, Applebot-Extended, and others). Respectful
crawlers will honor it; malicious ones won't. This disclaimer exists
so that any downstream dispute is on-the-record and not ambiguous.

---

## License

**[GNU Affero General Public License v3](LICENSE)**. Copyright (C) 2026 Faisal Ijaz.

**Why AGPL?** This is a planning tool, not a product. If someone forks it, extends it, and runs it as a hosted SaaS, AGPL ensures the improvements come back to the community instead of disappearing into a proprietary product. For plain local use (open the HTML in a browser, generate a workbook, hand it to a client) there's no obligation beyond preserving the copyright notice.

**Practical implications:**
- You can use, fork, modify, and distribute this software freely.
- Any fork you distribute must stay under AGPL v3.
- If you run a modified version as a **network service**, you must make the modified source available to users of that service.
- Opening the standalone workbook locally in a browser is not "network use" — no obligation.
- Preserve the copyright notice in all redistributed copies, including generated workbooks.

**For dual-licensing** (non-AGPL commercial license): message [Faisal Ijaz](https://www.linkedin.com/in/faisal-ijaz-a8630832/) on LinkedIn.

Full license text in [LICENSE](LICENSE) or at <https://www.gnu.org/licenses/agpl-3.0.html>.

---

## Credits

Built by [Faisal Ijaz](https://github.com/faisal-ijaz) for real client migrations.
Enterprise sample data modeled on a 42 TB / 976K-file / 101-folder Northgate Consulting Group fixture that triggers every edge case the tool was built to handle (private channels, deep nesting, >100K-item warnings, size-distribution extremes, folder-mapping ambiguity).
