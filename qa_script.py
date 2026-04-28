#!/usr/bin/env python3
"""Discover clickable content elements on a page and capture adobeDataLayer QA."""

import argparse
import json
import os
import time
from collections import defaultdict
from typing import Any, Dict, List
from urllib.parse import urlparse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from playwright.sync_api import sync_playwright

from config import DEFAULT_URL, HEADLESS_DEFAULT


OUTPUT_DIR = "output"

QA_COLUMNS = [
    "element_id",
    "section_index",
    "section_name",
    "sub_group",
    "element_type",
    "element_tag",
    "visible_text",
    "css_selector",
    "href_path",
    "event_name",
    "clickLocation",
    "clickText",
    "clickDescription",
    "clickName",
    "clickAction",
    "qa_notes",
    "event_fired",
    "event_count",
    "raw_push_array",
]

QA_COLUMN_WIDTHS = {
    "A": 10,
    "B": 10,
    "C": 25,
    "D": 35,
    "E": 8,
    "F": 35,
    "G": 50,
    "H": 35,
    "I": 14,
    "J": 22,
    "K": 16,
    "L": 40,
    "M": 55,
    "N": 22,
    "O": 14,
    "P": 65,
    "Q": 12,
    "R": 12,
    "S": 80,
}

# Injected via context.add_init_script so it runs before any page JS — page.evaluate()
# would be too late and could miss pushes that fire during initial page load.
INIT_SCRIPT = """
(() => {
  if (!window.__qaHistoryPatched) {
    history.pushState = () => {};
    history.replaceState = () => {};
    window.onbeforeunload = () => 'blocked';
    window.__qaHistoryPatched = true;
  }

  window.__capturedPushes = window.__capturedPushes || [];

  if (!window.__qaDataLayerSetterInstalled) {
    let adobeDataLayerValue = window.adobeDataLayer;
    // Property setter catches the case where the page creates adobeDataLayer after
    // this script runs — the site initialises it lazily via GTM on some pages.
    Object.defineProperty(window, 'adobeDataLayer', {
      configurable: true,
      get() {
        return adobeDataLayerValue;
      },
      set(value) {
        adobeDataLayerValue = value;
        setTimeout(() => window.__patchDataLayer && window.__patchDataLayer(), 0);
      }
    });
    window.__qaDataLayerSetterInstalled = true;
  }

  window.__patchDataLayer = function() {
    const layer = window.adobeDataLayer;
    if (!layer || (layer.push && layer.push.__qaWrapper)) return;

    const original = typeof layer.push === 'function'
      ? layer.push.bind(layer)
      : Array.prototype.push.bind(layer);

    const wrappedPush = function(obj) {
      if (obj && obj.event) {
        // Deep-copy so later mutations to the push object don't corrupt the capture
        window.__capturedPushes.push(JSON.parse(JSON.stringify(obj)));
      }
      return original(obj);
    };
    wrappedPush.__qaWrapper = true;
    layer.push = wrappedPush;
  };

  window.__patchDataLayer();
  // Poll in case the layer is replaced after init (some GTM setups swap the array)
  if (!window.__qaPatchInterval) {
    window.__qaPatchInterval = setInterval(() => {
      window.__patchDataLayer();
    }, 50);
  }
})();
"""

DISCOVERY_SCRIPT = """
() => {
  const excludedSelectors = [
    "header", "footer", "nav",
    "[role='banner']", "[role='contentinfo']", "[role='navigation']",
    "[class*='sticky']", "[class*='navbar']", "[class*='nav-bar']",
    "[class*='cookie']", "[class*='consent']",
    "[class*='modal']", "[class*='overlay']",
    "[class*='skip-link']", "[class*='audioeye']",
  ];
  const candidateSelector = [
    "a[href]", "button", "[role='button']",
    "[onclick]", "[data-track]", "[data-event]", "[data-atg]"
  ].join(",");
  const controlPattern = /(arrow|prev|next|dot|pagination|pager|indicator|control)/i;
  const carouselPattern = /(carousel|slider|swiper|slick|glide|splide)/i;
  const sectionPattern = /(section|widget|container)/i;

  function cleanText(value) {
    return (value || "").replace(/\\s+/g, " ").trim();
  }

  function cssEscape(value) {
    if (window.CSS && window.CSS.escape) return window.CSS.escape(value);
    return String(value).replace(/[^a-zA-Z0-9_-]/g, "\\\\$&");
  }

  function uniqueSelector(el) {
    if (el.id && document.querySelectorAll(`#${cssEscape(el.id)}`).length === 1) {
      return `#${cssEscape(el.id)}`;
    }

    const parts = [];
    let current = el;

    while (current && current.nodeType === Node.ELEMENT_NODE && current !== document.body) {
      let part = current.tagName.toLowerCase();

      const testId = current.getAttribute("data-testid");
      if (testId) {
        part += `[data-testid="${testId.replace(/"/g, "\\\\\\"")}"]`;
        parts.unshift(part);
        const selector = parts.join(" > ");
        if (document.querySelectorAll(selector).length === 1) return selector;
        current = current.parentElement;
        continue;
      }

      const parent = current.parentElement;
      if (parent) {
        const sameTagSiblings = Array.from(parent.children)
          .filter((child) => child.tagName === current.tagName);
        if (sameTagSiblings.length > 1) {
          part += `:nth-of-type(${sameTagSiblings.indexOf(current) + 1})`;
        }
      }

      parts.unshift(part);
      const selector = parts.join(" > ");
      if (document.querySelectorAll(selector).length === 1) return selector;
      current = current.parentElement;
    }

    return parts.join(" > ");
  }

  function isExcluded(el) {
    return excludedSelectors.some((selector) => {
      const match = el.closest(selector);
      return match &&
        match !== document.body &&
        match !== document.documentElement;
    });
  }

  function isVisible(el) {
    const rect = el.getBoundingClientRect();
    const style = window.getComputedStyle(el);
    return rect.width > 0 &&
      rect.height > 0 &&
      style.visibility !== "hidden" &&
      style.display !== "none" &&
      Number(style.opacity || 1) !== 0;
  }

  function carouselRoot(el) {
    let current = el.parentElement;
    while (current && current !== document.body) {
      const marker = [
        current.className,
        current.id,
        current.getAttribute("aria-roledescription"),
        current.getAttribute("role"),
      ].join(" ");
      if (carouselPattern.test(marker)) return current;
      current = current.parentElement;
    }
    return null;
  }

  function slideRoot(el) {
    return el.closest("[data-testid^='slide-']");
  }

  function isCarouselControl(el) {
    const marker = [
      el.className,
      el.id,
      el.getAttribute("aria-label"),
      el.getAttribute("role"),
      cleanText(el.innerText),
    ].join(" ");
    return controlPattern.test(marker);
  }

  function isAddToCartButton(el) {
    const marker = [
      el.tagName,
      el.className,
      el.id,
      el.getAttribute("data-testid"),
      el.getAttribute("aria-label"),
      cleanText(el.innerText),
    ].join(" ");
    return el.tagName.toLowerCase() === "button" &&
      /add\\s*to\\s*cart/i.test(marker);
  }

  function isWrapperAnchor(el) {
    return el.tagName.toLowerCase() === "a" &&
      el.querySelector("a[href], button, [role='button'], [onclick], [data-track], [data-event], [data-atg]");
  }

  function isTrackableElement(el) {
    const tag = el.tagName.toLowerCase();
    return tag === "a" && cleanText(el.innerText + el.getAttribute("aria-label") + el.getAttribute("title") + altText(el));
  }

  function altText(el) {
    if (el.getAttribute("alt")) return cleanText(el.getAttribute("alt"));
    const img = el.querySelector("img[alt]");
    return img ? cleanText(img.getAttribute("alt")) : "";
  }

  function visibleText(el) {
    return cleanText(el.innerText) ||
      cleanText(el.getAttribute("aria-label")) ||
      cleanText(el.getAttribute("title")) ||
      altText(el);
  }

  function elementType(el) {
    const marker = [
      el.className,
      el.getAttribute("data-testid"),
      el.getAttribute("data-section"),
      el.getAttribute("data-text"),
      el.getAttribute("role"),
      cleanText(el.innerText),
    ].join(" ");

    if (el.querySelector("img, picture, svg")) {
      return "image";
    }

    if (/(button|btn|cta|offer|shop now|learn more|sign up)/i.test(marker)) {
      return "button";
    }

    if (
      el.closest("h1, h2, h3, h4, strong") ||
      el.querySelector("strong")
    ) {
      return "headline";
    }

    return "link";
  }

  function subGroupLabel(el) {
    const tile = slideRoot(el);
    if (!tile) return visibleText(el);

    const label = cleanText(tile.querySelector("h1, h2, h3, h4")?.innerText) ||
      visibleText(el);
    return label;
  }

  function subGroupKey(el) {
    const tile = slideRoot(el);
    if (tile) {
      return tile.getAttribute("data-testid") || uniqueSelector(tile);
    }

    return "";
  }

  function nearestHeadingText(el) {
    const tile = slideRoot(el);
    let current = carouselRoot(el) || (tile ? tile.parentElement : el);

    while (current && current !== document.body) {
      if (/^H[1-4]$/i.test(current.tagName) && cleanText(current.innerText)) {
        return cleanText(current.innerText);
      }

      const previousHeadings = [];
      let sibling = current.previousElementSibling;
      while (sibling) {
        if (/^H[1-4]$/i.test(sibling.tagName) && cleanText(sibling.innerText)) {
          previousHeadings.push(cleanText(sibling.innerText));
        }
        sibling = sibling.previousElementSibling;
      }
      if (previousHeadings.length) return previousHeadings[0];

      const parent = current.parentElement;
      if (parent) {
        const parentMarker = `${parent.className} ${parent.id}`;
        const headings = Array.from(parent.querySelectorAll("h1, h2, h3, h4"))
          .filter((heading) => {
            const headingRect = heading.getBoundingClientRect();
            const elRect = el.getBoundingClientRect();
            return cleanText(heading.innerText) && headingRect.top <= elRect.top + 20;
          });
        if (headings.length) return cleanText(headings[headings.length - 1].innerText);

        if (sectionPattern.test(parentMarker)) {
          const label = cleanText(parent.getAttribute("aria-label")) ||
            cleanText(parent.getAttribute("data-title")) ||
            cleanText(parent.getAttribute("data-section-name"));
          if (label) return label;
        }
      }

      current = current.parentElement;
    }

    return "";
  }

  function fallbackSectionName(el) {
    const rect = el.getBoundingClientRect();
    const scrollTop = window.scrollY || document.documentElement.scrollTop;
    const y = rect.top + scrollTop;
    const pageHeight = Math.max(
      document.body.scrollHeight,
      document.documentElement.scrollHeight,
      window.innerHeight
    );
    const bucketStart = Math.min(80, Math.floor((y / pageHeight) * 5) * 20);
    return `${bucketStart}-${bucketStart + 20}% of page`;
  }

  const scope = document.querySelector("main, [role='main']") || document.body;
  const candidates = Array.from(scope.querySelectorAll(candidateSelector));

  return candidates
    .filter((el) => isVisible(el))
    .filter((el) => !isExcluded(el))
    .filter((el) => isTrackableElement(el))
    .filter((el) => !isCarouselControl(el))
    .filter((el) => !isAddToCartButton(el))
    .filter((el) => !isWrapperAnchor(el))
    .map((el) => {
      const rect = el.getBoundingClientRect();
      const href = el.getAttribute("href") || "";
      const sectionName = nearestHeadingText(el) || fallbackSectionName(el);
      const selector = uniqueSelector(el);
      return {
        element_tag: el.tagName.toLowerCase(),
        visible_text: visibleText(el),
        alt_text: altText(el),
        href,
        css_selector: selector,
        selector_index: Array.from(document.querySelectorAll(selector)).indexOf(el),
        section_name: sectionName,
        element_type: elementType(el),
        sub_group_key: subGroupKey(el),
        sub_group_label: subGroupLabel(el),
        top: rect.top + window.scrollY,
        left: rect.left + window.scrollX,
      };
    });
}
"""


def domain_slug(url: str) -> str:
    """Extract a short site identifier from a URL: 'https://www.laithwaites.com/wine' → 'laithwaites'."""
    host = urlparse(url).netloc.replace("www.", "")
    return host.split(".")[0] or "site"


def auth_state_path(url: str) -> str:
    """Return the auth state filename for a given site URL."""
    return f"{domain_slug(url)}_auth.json"


def output_path(url: str, logged_in: bool) -> str:
    """Return the workbook output path derived from the target domain."""
    suffix = "logged_in" if logged_in else "logged_out"
    return os.path.join(OUTPUT_DIR, f"{domain_slug(url)}_{suffix}.xlsx")


def href_path(href: str) -> str:
    """Return only the URL path, with query strings and fragments removed."""
    if not href:
        return ""

    parsed = urlparse(href)
    if parsed.scheme or parsed.netloc:
        return parsed.path or "/"

    return urlparse(href).path


def assign_element_ids(elements: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Assign E[section]-[element] IDs in top-to-bottom section order."""
    section_indexes: Dict[str, int] = {}
    section_counts: Dict[int, int] = defaultdict(int)

    for element in elements:
        section_name = element["section_name"] or "Unknown section"
        if section_name not in section_indexes:
            section_indexes[section_name] = len(section_indexes) + 1

        section_index = section_indexes[section_name]
        section_counts[section_index] += 1

        element["section_index"] = section_index
        element["element_id"] = f"E{section_index}-{section_counts[section_index]:02d}"

    return elements


def title_case_label(value: str) -> str:
    """Return a compact readable label for subgroup names."""
    value = " ".join((value or "").split())
    if not value:
        return "Unknown"

    if value.isupper():
        return value.title()

    return value


def assign_sub_groups(elements: List[Dict[str, Any]]) -> None:
    """Assign readable subgroup labels for related card/tile links."""
    key_labels: Dict[str, str] = {}

    for element in elements:
        key = element.get("_sub_group_key") or ""
        if not key:
            continue

        label = title_case_label(
            element.get("_sub_group_label")
            or element.get("visible_text")
            or element.get("alt_text")
            or element.get("href_path")
        )
        existing = key_labels.get(key)
        if not existing or existing == "Unknown" or existing.lower() == "banner":
            key_labels[key] = label

    for element in elements:
        label = ""
        key = element.get("_sub_group_key") or ""

        if key:
            label = key_labels.get(key, "")

        if not label:
            label = title_case_label(
                element.get("visible_text")
                or element.get("alt_text")
                or element.get("href_path")
            )

        section_label = element["section_name"].rstrip(":")
        element["sub_group"] = f"{section_label}: {label}"


def sort_elements_for_grouped_ids(elements: List[Dict[str, Any]]) -> None:
    """Sort rows so IDs are sequential within section and subgroup."""
    section_order: Dict[str, int] = {}
    subgroup_order: Dict[tuple, int] = {}
    type_order = {
        "image": 0,
        "headline": 1,
        "button": 2,
        "link": 3,
    }

    for element in elements:
        section_name = element["section_name"]
        if section_name not in section_order:
            section_order[section_name] = len(section_order)
        subgroup_key = (section_name, element["sub_group"])
        if subgroup_key not in subgroup_order:
            subgroup_order[subgroup_key] = len(subgroup_order)

    elements.sort(
        key=lambda element: (
            section_order[element["section_name"]],
            subgroup_order[(element["section_name"], element["sub_group"])],
            type_order.get(element["element_type"], 99),
            element["_top"],
            element["_left"],
        )
    )


def build_elements(raw_elements: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Normalize raw browser discovery results into output rows."""
    elements = []
    for raw_element in raw_elements:
        element = {
            "section_name": raw_element.get("section_name") or "Unknown section",
            "sub_group": "",
            "element_type": raw_element.get("element_type") or "link",
            "element_tag": raw_element.get("element_tag") or "",
            "visible_text": raw_element.get("visible_text") or "",
            "alt_text": raw_element.get("alt_text") or "",
            "href_path": href_path(raw_element.get("href") or ""),
            "css_selector": raw_element.get("css_selector") or "",
            "_selector_index": max(raw_element.get("selector_index") or 0, 0),
            "_sub_group_key": raw_element.get("sub_group_key") or "",
            "_sub_group_label": raw_element.get("sub_group_label") or "",
            "_top": raw_element.get("top") or 0,
            "_left": raw_element.get("left") or 0,
        }
        elements.append(element)

    elements.sort(key=lambda item: (item["_top"], item["_left"]))
    assign_sub_groups(elements)
    sort_elements_for_grouped_ids(elements)
    elements = assign_element_ids(elements)

    return elements


def wait_for_page_ready(page, timeout_ms: int = 10000) -> None:
    """Wait for the page to settle after navigation.

    networkidle is ideal but many ad-heavy sites never reach it — continuous
    analytics pings keep the network permanently busy. We try for 10 s and
    fall back to a 2 s fixed wait so the script doesn't hang on those sites.
    """
    try:
        page.wait_for_load_state("networkidle", timeout=timeout_ms)
    except Exception:
        page.wait_for_timeout(2000)


def discover_elements_on_page(page) -> List[Dict[str, Any]]:
    """Discover clickable content elements on the current browser page."""
    raw_elements = page.evaluate(DISCOVERY_SCRIPT)
    return build_elements(raw_elements)


def capture_pushes(page, timeout_ms: int = 600, stable_ms: int = 150) -> List[Dict[str, Any]]:
    """Poll captured adobeDataLayer pushes until stable or timed out.

    Polling rather than a fixed sleep handles the common case where the event
    fires in <50 ms — we return early instead of waiting the full timeout.
    stable_ms is the quiet period required after the last push before we
    consider the burst complete (a single click can fire multiple events).
    """
    start = time.monotonic() * 1000
    last_count = 0
    stable_since = None

    while True:
        pushes = page.evaluate("window.__capturedPushes || []")
        now = time.monotonic() * 1000
        elapsed = now - start

        if len(pushes) > last_count:
            last_count = len(pushes)
            stable_since = now
        elif last_count > 0 and stable_since and (now - stable_since) >= stable_ms:
            break

        if elapsed >= timeout_ms:
            break

        time.sleep(0.05)

    return page.evaluate("window.__capturedPushes || []")


def dispatch_safe_click(page, selector: str, selector_index: int = 0) -> None:
    """Click an element while temporarily removing href navigation.

    Two-layer protection: (1) history API is blocked by INIT_SCRIPT, but
    React/Next.js routers can still navigate via anchor default behavior even
    without pushState. (2) We strip href from the clicked element *and* all
    ancestor anchors before dispatching so the browser never follows the link,
    then restore them afterward so the DOM is unchanged for subsequent clicks.
    The capture-phase preventDefault listener is a belt-and-suspenders catch
    for any onClick handler that calls window.location.assign().
    """
    page.evaluate(
        """({sel, selectorIndex}) => {
          const matches = Array.from(document.querySelectorAll(sel));
          const el = matches[selectorIndex] || matches[0];
          if (!el) return;
          el.scrollIntoView({block: 'center', inline: 'center'});
          window.__restoreHrefs = [];
          window.__qaPreventNextClick = function(event) {
            event.preventDefault();
          };
          document.addEventListener('click', window.__qaPreventNextClick, {
            capture: true,
            once: true
          });
          let current = el;
          while (current && current !== document.body) {
            if (current.tagName && current.tagName.toLowerCase() === 'a') {
              window.__restoreHrefs.push({
                node: current,
                href: current.getAttribute('href')
              });
              current.removeAttribute('href');
            }
            current = current.parentElement;
          }
        }""",
        {"sel": selector, "selectorIndex": selector_index},
    )

    try:
        page.locator(selector).nth(selector_index).click(timeout=5000, force=True)
    finally:
        page.evaluate(
            """() => {
              if (window.__qaPreventNextClick) {
                document.removeEventListener('click', window.__qaPreventNextClick, true);
                window.__qaPreventNextClick = null;
              }
              (window.__restoreHrefs || []).forEach((entry) => {
                if (entry.href) entry.node.setAttribute('href', entry.href);
              });
              window.__restoreHrefs = [];
            }"""
        )


def click_element_and_capture(page, element: Dict[str, Any], target_url: str) -> Dict[str, Any]:
    """Click one discovered element and return event capture details."""
    page.evaluate("window.__capturedPushes = []")
    before_path = page.evaluate("window.location.pathname")
    warning = ""

    try:
        dispatch_safe_click(page, element["css_selector"], element.get("_selector_index", 0))
        pushes = capture_pushes(page)
        if not pushes:
            page.wait_for_timeout(250)
            page.evaluate("window.__capturedPushes = []")
            dispatch_safe_click(page, element["css_selector"], element.get("_selector_index", 0))
            pushes = capture_pushes(page)
    except Exception as exc:
        pushes = []
        warning = f"click error: {exc}"

    after_path = page.evaluate("window.location.pathname")
    if after_path != before_path:
        warning = "async navigation suspected - history API block may not have held"
        print(f"Warning for {element['element_id']}: {warning}")
        page.goto(target_url, wait_until="domcontentloaded")
        wait_for_page_ready(page)

    return {
        "pushes": pushes,
        "navigation_warning": warning,
    }


def click_data(push: Dict[str, Any]) -> Dict[str, Any]:
    """Extract the standard eventData.click object from a push."""
    event_data = push.get("eventData") if isinstance(push, dict) else {}
    click = event_data.get("click") if isinstance(event_data, dict) else {}
    return click if isinstance(click, dict) else {}


def append_note(existing: str, note: str) -> str:
    """Append a QA note using semicolon separators."""
    if not note:
        return existing
    if not existing:
        return note
    return f"{existing}; {note}"


def build_qa_rows(elements: List[Dict[str, Any]], captures: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Merge element metadata and captured pushes into workbook rows."""
    rows = []

    for element, capture in zip(elements, captures):
        pushes = capture["pushes"]
        first_push = pushes[0] if pushes else {}
        click = click_data(first_push)
        event_count = len(pushes)
        event_fired = event_count > 0
        raw_push_array = json.dumps(pushes, ensure_ascii=False)

        row = {
            "element_id": element["element_id"],
            "section_index": element["section_index"],
            "section_name": element["section_name"],
            "sub_group": element["sub_group"],
            "element_type": element["element_type"],
            "element_tag": element["element_tag"],
            "visible_text": element["visible_text"],
            "css_selector": element["css_selector"],
            "href_path": element["href_path"],
            "event_name": first_push.get("event", "") if event_fired else "",
            "clickLocation": click.get("clickLocation", ""),
            "clickText": click.get("clickText", ""),
            "clickDescription": click.get("clickDescription", ""),
            "clickName": click.get("clickName", ""),
            "clickAction": click.get("clickAction", ""),
            "qa_notes": "",
            "event_fired": event_fired,
            "event_count": event_count,
            "raw_push_array": raw_push_array,
        }

        location = str(row["clickLocation"] or "").strip()
        text = str(row["clickText"] or "").strip()

        if not event_fired:
            row["qa_notes"] = append_note(row["qa_notes"], "no event captured")
        if event_fired and location.casefold() == "unknown":
            row["qa_notes"] = append_note(row["qa_notes"], "clickLocation=unknown")
        if event_fired and not text:
            row["qa_notes"] = append_note(row["qa_notes"], "clickText missing")
        if text.casefold().endswith(" image"):
            row["qa_notes"] = append_note(row["qa_notes"], "clickText has image suffix")
        if event_count > 1:
            row["qa_notes"] = append_note(row["qa_notes"], "multiple pushes fired")
        if capture["navigation_warning"]:
            row["qa_notes"] = append_note(row["qa_notes"], capture["navigation_warning"])

        rows.append(row)

    add_casing_notes(rows)
    return rows


def add_casing_notes(rows: List[Dict[str, Any]]) -> None:
    """Flag clickText casing differences within each section."""
    grouped: Dict[tuple, set] = defaultdict(set)
    for row in rows:
        text = str(row.get("clickText") or "").strip()
        if text:
            grouped[(row["section_name"], text.casefold())].add(text)

    inconsistent = {
        key for key, exact_values in grouped.items()
        if len(exact_values) > 1
    }

    for row in rows:
        text = str(row.get("clickText") or "").strip()
        if text and (row["section_name"], text.casefold()) in inconsistent:
            row["qa_notes"] = append_note(row["qa_notes"], "casing inconsistency")


def row_fill(row: Dict[str, Any]) -> PatternFill:
    """Return the Excel fill color for a QA row."""
    green = PatternFill("solid", fgColor="C6EFCE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    red = PatternFill("solid", fgColor="FFC7CE")

    if not row["event_fired"]:
        return red

    location = str(row["clickLocation"] or "").strip()
    text = str(row["clickText"] or "").strip()
    good = (
        location
        and location.casefold() != "unknown"
        and text
        and not text.casefold().endswith(" image")
    )
    return green if good else yellow


def write_qa_workbook(rows: List[Dict[str, Any]], path: str, slug: str = "qa") -> None:
    """Write the formatted QA workbook."""
    wb = Workbook()
    ws = wb.active
    ws.title = slug

    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")

    for col_index, column in enumerate(QA_COLUMNS, 1):
        cell = ws.cell(row=1, column=col_index, value=column)
        cell.fill = header_fill
        cell.font = header_font

    for row_index, row in enumerate(rows, 2):
        fill = row_fill(row)
        for col_index, column in enumerate(QA_COLUMNS, 1):
            cell = ws.cell(row=row_index, column=col_index, value=row.get(column, ""))
            cell.fill = fill

    for column_letter, width in QA_COLUMN_WIDTHS.items():
        ws.column_dimensions[column_letter].width = width

    ws.freeze_panes = "A2"
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)


def run_qa(url: str, logged_in: bool = False, auth_state: str = "") -> None:
    """Run discovery, click capture, and workbook generation."""
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    slug = domain_slug(url)
    auth_file = auth_state or auth_state_path(url)
    workbook_path = output_path(url, logged_in)
    run_label = "logged-in" if logged_in else "logged-out"

    if logged_in and not os.path.exists(auth_file):
        raise SystemExit(
            f"{auth_file} not found. Run: python save_login.py --url {url}"
        )

    print(f"Starting {run_label} QA run for {slug}...")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS_DEFAULT)
        context_kwargs: Dict[str, Any] = {}
        if logged_in:
            context_kwargs["storage_state"] = auth_file

        context = browser.new_context(**context_kwargs)
        context.add_init_script(INIT_SCRIPT)
        page = context.new_page()

        print(f"Navigating to {url}...")
        page.goto(url, wait_until="domcontentloaded")
        wait_for_page_ready(page)

        elements = discover_elements_on_page(page)
        print(f"\nDiscovered {len(elements)} elements\n")
        for el in elements:
            text = el["visible_text"] or el["alt_text"] or "(no text)"
            print(f"  {el['element_id']} | {el['section_name']} | {el['element_tag']} | {text}")

        captures = []
        print()
        for index, element in enumerate(elements, 1):
            print(f"Capturing {index}/{len(elements)}: {element['element_id']} {element['visible_text']}")
            captures.append(click_element_and_capture(page, element, url))

        failed_indexes = [
            index for index, capture in enumerate(captures)
            if not capture["pushes"]
        ]
        if failed_indexes:
            print(f"Retrying {len(failed_indexes)} no-event element(s) on fresh page loads...")

        # Retry on a fresh load because some elements only fire on first interaction
        # (e.g. lazy-initialised carousels or deferred GTM listeners).
        for index in failed_indexes:
            element = elements[index]
            page.goto(url, wait_until="domcontentloaded")
            wait_for_page_ready(page)
            page.evaluate(INIT_SCRIPT)
            print(f"Retrying {element['element_id']}: {element['visible_text']}")
            retry_capture = click_element_and_capture(page, element, url)
            if retry_capture["pushes"]:
                captures[index] = retry_capture

        browser.close()

    rows = build_qa_rows(elements, captures)
    write_qa_workbook(rows, workbook_path, slug=slug)
    print(f"\nQA workbook written to {workbook_path}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Discover and QA adobeDataLayer events on a page")
    parser.add_argument(
        "--url",
        default=DEFAULT_URL,
        help=f"Page URL to inspect (default: {DEFAULT_URL})",
    )
    parser.add_argument(
        "--logged-in",
        action="store_true",
        help="Run as an authenticated user (loads domain-derived auth state file)",
    )
    parser.add_argument(
        "--auth-state",
        default="",
        help="Path to auth state JSON (default: derived from --url, e.g. laithwaites_auth.json)",
    )
    args = parser.parse_args()

    run_qa(args.url, logged_in=args.logged_in, auth_state=args.auth_state)


if __name__ == "__main__":
    main()
