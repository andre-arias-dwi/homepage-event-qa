# adobeDataLayer QA Tool

Clicks every clickable element in the main content area of a webpage, intercepts all `adobeDataLayer` pushes fired on each click, and outputs a color-coded Excel file for QA analysis.

Works on any site that uses `adobeDataLayer`. Default target is wsjwine.com; pass `--url` to run against any other site.

---

## Installation

```bash
pip install playwright pandas openpyxl pillow
playwright install chromium
```

---

## Usage

### Logged-out run (default)

```bash
python qa_script.py
# → output/wsjwine_logged_out.xlsx

python qa_script.py --url https://www.laithwaites.com
# → output/laithwaites_logged_out.xlsx
```

### Logged-in run

First, capture a session for the target site (opens a visible browser):

```bash
python save_login.py
# → wsjwine_auth.json

python save_login.py --url https://www.laithwaites.com
# → laithwaites_auth.json
```

Log in manually in the browser window, then press Enter in the terminal. Then run:

```bash
python qa_script.py --logged-in
# auto-loads wsjwine_auth.json, writes output/wsjwine_logged_in.xlsx

python qa_script.py --url https://www.laithwaites.com --logged-in
# auto-loads laithwaites_auth.json, writes output/laithwaites_logged_in.xlsx
```

If your auth file is named differently, pass it explicitly:

```bash
python qa_script.py --logged-in --auth-state my_session.json
```

---

## Output columns

### output/[site]_logged_out.xlsx / [site]_logged_in.xlsx

Columns A–I are element metadata; columns J–S are event capture results:

| Column | Field | Description |
| ------ | ----- | ----------- |
| A | `element_id` | Stable ID in `E[section]-[index]` format (e.g. `E2-03`) |
| B | `section_index` | Numeric section order, top to bottom |
| C | `section_name` | Nearest heading or section label |
| D | `sub_group` | Card/tile grouping label within the section |
| E | `element_type` | `image`, `headline`, `button`, or `link` |
| F | `element_tag` | HTML tag (`a`, `button`, etc.) |
| G | `visible_text` | Visible text or alt text of the element |
| H | `css_selector` | Unique CSS selector used to locate the element |
| I | `href_path` | URL path only — no query strings or fragments |
| J | `event_name` | `event` value from the first push (e.g. `homeSectionBanner`) |
| K | `clickLocation` | `eventData.click.clickLocation` |
| L | `clickText` | `eventData.click.clickText` |
| M | `clickDescription` | `eventData.click.clickDescription` |
| N | `clickName` | `eventData.click.clickName` |
| O | `clickAction` | `eventData.click.clickAction` |
| P | `qa_notes` | Auto-generated warnings (see below) |
| Q | `event_fired` | `true` / `false` |
| R | `event_count` | Number of pushes captured for this click |
| S | `raw_push_array` | Full JSON array of all captured pushes |

---

## Row color coding

| Color | Meaning |
| ----- | ------- |
| Green | Event fired, `clickLocation` is set and not `"unknown"`, `clickText` is present and doesn't end with `" image"` |
| Yellow | Event fired but one or more of the above checks failed |
| Red | No event was captured |

---

## Auto-generated qa_notes

| Note | Trigger |
| ---- | ------- |
| `no event captured` | No `adobeDataLayer` push detected within the capture window |
| `clickLocation=unknown` | Event fired but `clickLocation` value is `"unknown"` |
| `clickText missing` | Event fired but `clickText` is empty |
| `clickText has image suffix` | `clickText` ends with `" image"` |
| `casing inconsistency` | Same text in different casing across elements in the same section |
| `multiple pushes fired` | More than one push captured for a single click |
| `async navigation suspected` | Page URL changed after click despite navigation block |

Multiple notes are joined with semicolons.

---

## Using with a different site

1. Run a logged-out pass first to see what gets discovered:

   ```bash
   python qa_script.py --url https://www.example.com
   ```

2. Check the terminal output and xlsx. If nav or footer links are slipping through, add their class or ID patterns to `excludedSelectors` at the top of `DISCOVERY_SCRIPT` in `qa_script.py`.

3. If events are firing but `clickLocation`/`clickText` columns are empty, inspect column S (`raw_push_array`) to see the actual event structure — the site may use different nesting than `eventData.click.*`.

4. If events seem slow to fire, increase `timeout_ms` in the `capture_pushes()` call inside `run_qa()` from `600` to `1000`.

---

## Known limitations

- **Carousels**: only the currently visible slide is captured. Carousel navigation arrows and pagination dots are excluded by design.
- **Nav and footer**: excluded from discovery. Only the main content area is tested.
- **Bot detection**: sites with aggressive bot detection (Cloudflare, etc.) may serve a challenge page instead of the real content. If the element list looks empty or wrong, set `HEADLESS_DEFAULT = False` in `config.py` and re-run to see what the browser actually loads.
- **Auth state expiry**: auth JSON files expire with the browser session. If a logged-in run starts behaving like a logged-out run, re-run `save_login.py` to refresh.
- **Selector stability**: element IDs and CSS selectors are stable as long as the page structure doesn't change. After a site redesign, re-run `qa_script.py` to get fresh selectors.
