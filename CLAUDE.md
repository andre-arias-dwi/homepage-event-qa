# Homepage QA Script — Project Context

## What this project does
Automated QA tool that clicks every clickable element in the
main content area of a webpage, intercepts all adobeDataLayer
pushes fired on each click, and outputs a color-coded Excel
file for QA analysis.

Two-phase workflow:
1. **Discovery run** — script finds all elements, clicks each,
   captures events, outputs element_map.csv and qa_results.xlsx
2. **Targeted run** (optional) — user annotates element_map.csv
   to flag specific elements; script re-runs only those rows

Both logged-out and logged-in states are supported via a
saved auth state file.

---

## File structure

```
homepage-qa/
├── CLAUDE.md
├── save_login.py           ← one-time: captures auth state
├── qa_script.py            ← main discovery + capture run
├── targeted_run.py         ← re-runs annotated element_map rows
├── auth_state.json         ← created by save_login.py, gitignored
├── reference/
│   └── wsjwine_dl_events_v2.xlsx  ← format reference + real example
└── output/
    ├── element_map.csv     ← element list for user annotation
    ├── qa_logged_out.xlsx  ← full event capture, logged out
    ├── qa_logged_in.xlsx   ← full event capture, logged in
    └── page_annotated.png  ← optional, only with --annotate flag
```

---

## Tech stack
- Python + Playwright (Chromium, headless by default)
- openpyxl (Excel output with color coding)
- pandas (CSV output for element_map)
- Pillow (only needed for --annotate flag)

Install:
```bash
pip install playwright pandas openpyxl pillow
playwright install chromium
```

---

## The adobeDataLayer event structure

Events push to window.adobeDataLayer first. GTM may relay to
dataLayer afterward. Always intercept adobeDataLayer as the
source of truth — never dataLayer.

Example push:
```json
{
  "event": "homeSectionBanner",
  "eventData": {
    "click": {
      "clickDescription": "home:categories:Red Wine",
      "clickName": "home sections click",
      "clickLocation": "categories",
      "clickText": "Red Wine",
      "clickAction": "navigation"
    }
  }
}
```

Event structure is INCONSISTENT across elements — some have
different nesting, extra fields, or missing fields. The script
must capture the full raw push as a JSON string AND flatten
all discovered keys into individual columns, using null for
any missing fields.

A single click may fire MORE THAN ONE push. Capture all of
them within the poll window and store as a JSON array in
raw_push_array. If multiple pushes fire, use push[0] for the
individual flattened columns and set event_count > 1 as a
flag for review.

---

## Navigation prevention — CRITICAL, implement first

Clicking links navigates away from the page and breaks the
script. Prevent this with two layers:

**Layer 1 — addInitScript (runs before page JS)**
Inject via page.add_init_script(), NOT page.evaluate().
page.evaluate() runs after page JS loads and will miss events
or fail to block navigation in time.

```javascript
// Injected via add_init_script:

// Block history API navigation
history.pushState = () => {};
history.replaceState = () => {};
window.onbeforeunload = () => 'blocked';

// Patch adobeDataLayer as soon as it exists
window.__capturedPushes = [];
window.__patchDataLayer = function() {
  if (!window.adobeDataLayer || window.adobeDataLayer.__patched) return;
  const original = window.adobeDataLayer.push.bind(window.adobeDataLayer);
  window.adobeDataLayer.push = function(obj) {
    if (obj && obj.event) {
      window.__capturedPushes.push(JSON.parse(JSON.stringify(obj)));
    }
    return original(obj);
  };
  window.adobeDataLayer.__patched = true;
};
const __dlInterval = setInterval(() => {
  if (window.adobeDataLayer) {
    window.__patchDataLayer();
    clearInterval(__dlInterval);
  }
}, 50);
```

**Layer 2 — remove href before click, restore after**
Even with history API blocked, anchor tags can still navigate.
Remove the href attribute before dispatching the click event,
then restore it:

```python
page.evaluate("""(sel) => {
  const el = document.querySelector(sel);
  if (!el) return;
  const href = el.getAttribute('href');
  el.removeAttribute('href');
  el.dispatchEvent(new MouseEvent('click', {
    bubbles: true, cancelable: true
  }));
  if (href) el.setAttribute('href', href);
}""", selector)
```

After every click, verify window.location.pathname has not
changed. If it has, log a warning ("async navigation
suspected — history API block may not have held") and
navigate back to the target URL before continuing.

---

## Event capture — poll, don't sleep

After each click, poll for pushes rather than sleeping:

```python
import asyncio

async def capture_pushes(page, timeout_ms=600, stable_ms=150):
    """
    Poll window.__capturedPushes until stable or timeout.
    Returns list of captured push objects.
    """
    start = asyncio.get_event_loop().time() * 1000
    last_count = 0
    stable_since = None

    while True:
        pushes = await page.evaluate("window.__capturedPushes")
        now = asyncio.get_event_loop().time() * 1000
        elapsed = now - start

        if len(pushes) > last_count:
            last_count = len(pushes)
            stable_since = now
        elif last_count > 0:
            if stable_since and (now - stable_since) >= stable_ms:
                break  # pushes have stopped arriving

        if elapsed >= timeout_ms:
            break

        await asyncio.sleep(0.05)  # 50ms poll interval

    return pushes
```

Before each element click, reset the capture array:
```python
await page.evaluate("window.__capturedPushes = []")
```

---

## Element discovery and scoping

Query candidate elements within the page content area only.
After finding candidates, filter out elements inside global
page chrome that appears on every page:

```python
EXCLUDED_SELECTORS = [
    "header", "footer", "nav",
    "[class*='sticky']", "[class*='navbar']", "[class*='nav-bar']",
    "[class*='cookie']", "[class*='consent']",
    "[class*='modal']", "[class*='overlay']",
]
```

Candidate element selectors to query:
```
a[href], button, [role="button"],
[onclick], [data-track], [data-event], [data-atg]
```

For each candidate, apply these filters before including it:

1. **Visible** — bounding box has width > 0 and height > 0
2. **Not in excluded region** — not inside any excluded selector
3. **In active carousel slide** — if inside a carousel, confirm
   its bounding box x-position falls within the viewport width.
   Do not click carousel nav arrows or pagination dots.
4. **Not a duplicate** — same href path + same visible text as
   an already-seen element → skip the later occurrence

**Do not interact with carousel controls.** Only capture
elements in the currently visible slide. Document in README
that carousels only capture slide 1 content.

---

## Section attribution

For each element, record which page section it belongs to.

Walk up the element's DOM ancestors looking for:
- An h1, h2, h3, or h4 element as a sibling or ancestor label
- An element whose class contains "section", "widget", or
  "container" that has a readable text label nearby

If no heading is found, bucket by vertical position as
a fallback (e.g. "0–20% of page", "20–40% of page", etc.).

Store the result in the nearest_section_heading column.

---

## Element ID format

Assign IDs as E[section_index]-[element_index_within_section],
zero-padded to two digits:

```
E1-01, E1-02, E2-01, E2-02, E3-01 ...
```

Section index is determined by the order sections are
encountered top-to-bottom. This makes IDs stable across runs
as long as the page structure doesn't change, and easy to
reference in bug reports ("fix the event on E4-02").

---

## Output spec

### element_map.csv
Written after element discovery, before any clicking.
User opens this, reviews the list, optionally adds an
`include` column (1 = run, 0 = skip), then passes it to
targeted_run.py.

Columns:
```
element_id, section_index, section_name, element_tag,
visible_text, alt_text, href_path, css_selector
```

`href_path` is the URL path only — strip query strings and
fragments using urllib.parse. Never store full URLs with
query parameters in any output file.

### qa_logged_out.xlsx / qa_logged_in.xlsx
Written after the full click-and-capture run.
Format must match reference/wsjwine_dl_events_v2.xlsx exactly.

**Column layout:**

Columns A–G: element map
```
A: element_id         (E1-01, E2-03, etc.)
B: section_index      (1, 2, 3, etc.)
C: section_name       (Hero Banner, Featured Categories, etc.)
D: element_tag        (a, button, div, etc.)
E: visible_text       (text content or alt text for images)
F: css_selector       (selector used to find this element)
G: href_path          (destination path, no query string)
```

Columns H–N: event capture
```
H: event_name         (from push[0].event)
I: clickLocation      (from push[0].eventData.click.clickLocation)
J: clickText          (from push[0].eventData.click.clickText)
K: clickDescription   (from push[0].eventData.click.clickDescription)
L: clickName          (from push[0].eventData.click.clickName)
M: clickAction        (from push[0].eventData.click.clickAction)
N: qa_notes           (auto-generated note + space for manual annotation)
```

Additional columns written but not primary:
```
O: event_fired        (true/false)
P: event_count        (number of pushes captured)
Q: raw_push_array     (full JSON array of all pushes)
```

**Header row:** bold white text on blue fill (#4472C4)

**Row color coding — applied to entire row including all columns:**

| Color  | Hex     | Condition |
|--------|---------|-----------|
| Green  | #C6EFCE | event_fired=true AND clickLocation is not null/empty/"unknown" AND clickText is not null/empty AND clickText does not end with "image" |
| Yellow | #FFEB9C | event_fired=true but any of the above checks fail |
| Red    | #FFC7CE | event_fired=false |

**Auto-generated qa_notes content:**
- If clickLocation is "unknown" → "⚠ clickLocation=unknown"
- If clickText ends with " image" → "⚠ clickText has image suffix"
- If clickText differs in casing from other elements in same section → "⚠ casing inconsistency"
- If event_count > 1 → "⚠ multiple pushes fired"
- If event_fired=false → "✗ no event captured"
- Append multiple notes with semicolons if more than one issue

**Column widths (set explicitly):**
```
A:10, B:10, C:25, D:8, E:35, F:50, G:35,
H:22, I:16, J:40, K:55, L:22, M:14, N:65,
O:12, P:12, Q:80
```

---

## Screenshots

No per-element screenshots. The element_id, section_name,
visible_text, and css_selector columns are sufficient to
locate any element in the browser or DevTools.

**Optional: --annotate flag**
When passed, generates a single full-page screenshot with
element bounding boxes and IDs drawn using Pillow.

```bash
python qa_script.py --annotate
# produces: output/page_annotated.png
```

Implementation: after element discovery (before clicking),
take a full-page Playwright screenshot, then use Pillow to
draw a labeled rectangle over each element's bounding box,
using the element_id as the label. Use alternating colors
to make adjacent elements distinguishable.

Do NOT build --annotate until the core script is working.
It is a documentation/handoff feature, not a QA feature.

---

## Auth

**save_login.py**
- Launches Chromium in non-headless mode
- Navigates to the site
- Prints a prompt: "Log in manually, then press Enter"
- After Enter: saves storage state to auth_state.json
- auth_state.json must be added to .gitignore

**qa_script.py flags**
```bash
python qa_script.py                          # logged-out run
python qa_script.py --logged-in              # logged-in run
python qa_script.py --logged-in --annotate   # with annotation
python qa_script.py --url https://example.com/page  # different page
```

Logged-in run loads auth_state.json via:
```python
context = browser.new_context(storage_state="auth_state.json")
```

---

## Known risks and mitigations

**Bot detection / Cloudflare**
After navigation, check that expected page content is present
(a known heading or landmark element). If not found, print a
clear warning: "Page may be showing a bot challenge — run
with headless=False to verify" and exit cleanly.

**Element matched is wrong (selector hits nav before section)**
querySelector returns the FIRST DOM match, which may be a
sticky nav link rather than the intended section element.
After finding each element, verify it passes the exclusion
filter. If the same href appears in both nav and a content
section, the exclusion filter must catch the nav version.

**Async navigation bypasses history block**
Some React/Next.js routers schedule navigation via setTimeout,
which fires after the synchronous JS block. After each click,
check window.location.pathname. If it changed, log the
element as "async navigation suspected", navigate back to the
target URL, and continue with the next element.

**Multiple elements fire identical events**
Expected — image link and headline text for the same card
often share identical event data. The output will show this
naturally. The qa_notes column does not flag this as an error,
but event_count and raw_push_array let the user investigate
if needed.

---

## What to build, in order

Build and confirm each step before moving to the next.
Do not move on without explicit confirmation.

1. **save_login.py** — auth state capture
2. **qa_script.py, phase 1** — element discovery only.
   Print element list to terminal and write element_map.csv.
   No clicking yet. Confirm the list looks right.
3. **qa_script.py, phase 2** — add click-and-capture.
   Write qa_logged_out.xlsx. Test on logged-out run.
4. Fix any selector or navigation issues found in step 3.
5. **Add --logged-in flag** support using auth_state.json.
6. **targeted_run.py** — reads annotated element_map.csv,
   re-runs only rows where include=1.
7. **Add --annotate flag** to qa_script.py using Pillow.
8. **Add inline comments** to every function in all files.
9. **Write README.md** (see spec below).

---

## README spec (write last)

The README must cover:
- Dependency installation
- How to run save_login.py
- How to run a logged-out discovery run
- How to open and annotate element_map.csv
- How to run a targeted pass with targeted_run.py
- How to adapt for a different page (change --url flag)
- What each column in the xlsx output means
- What the color coding means
- Known limitations:
  - Carousels: only active slide is captured
  - Nav and footer are excluded by design
  - Sites with aggressive bot detection may need headless=False
  - Auth state expires — re-run save_login.py if logged-in
    run starts failing
