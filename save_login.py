#!/usr/bin/env python3
"""Capture logged-in browser storage state for QA runs."""

import argparse
from pathlib import Path

from playwright.sync_api import sync_playwright

from config import DEFAULT_URL
from qa_script import domain_slug


def main():
    parser = argparse.ArgumentParser(description="Save browser auth state for a site")
    parser.add_argument(
        "--url",
        default=DEFAULT_URL,
        help=f"Site URL to log in to (default: {DEFAULT_URL})",
    )
    args = parser.parse_args()

    auth_path = Path(f"{domain_slug(args.url)}_auth.json")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        page.goto(args.url)
        input("Log in manually, then press Enter")

        context.storage_state(path=auth_path)
        print(f"Saved storage state to {auth_path}")

        browser.close()


if __name__ == "__main__":
    main()
