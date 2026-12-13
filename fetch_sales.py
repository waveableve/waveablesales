"""Log into the VE Hub, download the Store Manager sales export, publish the total.

Settings come from environment variables (GitHub Actions secrets, or set them
yourself when running on a computer). The password is never written to a file.

  VE_USERNAME   Hub username or email
  VE_PASSWORD   Hub password
  VE_STORE_ID   the long code in the Store Manager address:
                portal.veinternational.org/storemanager/<THIS PART>/salestransactions/
  START_DATE    first day to count, mm/dd/yyyy          (default 07/01/2026)
  METRIC        total | net_sales                        (default total)
  TOP_TEXT / MIDDLE_TEXT / WIDTH   what the image says   (WAVEABLE / SALES / 64)
"""
import os
import re
import sys
from datetime import date, timedelta

from urllib.parse import urljoin

from playwright.sync_api import sync_playwright

import sales_core

IDENTITY = "https://identity.veinternational.org"
HUB = "https://hub.veinternational.org/"
LOGIN_URL = IDENTITY + "/v1/users/login?next=/v1/apps/hub"
PORTAL = "https://portal.veinternational.org"
XLSX_MAGIC = b"PK"  # every .xlsx file starts with these two bytes


def need(name):
    value = os.environ.get(name, "").strip()
    if not value:
        sys.exit("Missing setting: " + name)
    return value


def _on_store_manager(page, sales_url):
    page.goto(sales_url)
    page.wait_for_load_state("networkidle")
    return "/storemanager/" in page.url


def _describe_links(page):
    """Link names and addresses (no query strings) to help find the portal link."""
    out = []
    for a in page.locator("a[href]").all()[:80]:
        try:
            text = " ".join((a.inner_text() or "").split())[:40]
            href = urljoin(page.url, a.get_attribute("href") or "").split("?")[0]
        except Exception:
            continue
        out.append("   %-40s %s" % (text or "(no text)", href))
    return "\n".join(out) or "   (no links found)"


def open_store_manager(page, sales_url):
    """The portal only lets you in after you arrive from the Hub. Try each way in."""
    if _on_store_manager(page, sales_url):
        return True

    # 1. Single sign-on addresses, same pattern as the Hub's own (/v1/apps/hub).
    for sso in (IDENTITY + "/v1/apps/portal", PORTAL + "/portal/", PORTAL + "/"):
        try:
            page.goto(sso)
            page.wait_for_load_state("networkidle")
        except Exception:
            continue
        if _on_store_manager(page, sales_url):
            return True

    # 2. Follow the Hub's own links to the portal, like clicking them by hand.
    page.goto(HUB)
    page.wait_for_load_state("networkidle")
    hrefs = []
    for a in page.locator("a[href]").all():
        try:
            href = urljoin(page.url, a.get_attribute("href") or "")
            text = (a.inner_text() or "").lower()
        except Exception:
            continue
        if re.search(r"portal\.veinternational|/apps/portal|storemanager", href) or \
           re.search(r"portal|store manager", text):
            if href not in hrefs and not href.startswith("javascript"):
                hrefs.append(href)
    for href in hrefs[:6]:
        try:
            page.goto(href)
            page.wait_for_load_state("networkidle")
        except Exception:
            continue
        if _on_store_manager(page, sales_url):
            return True
    return False


def download_export(username, password, store_id, start, end):
    base = "%s/storemanager/%s/salestransactions/" % (PORTAL, store_id)
    query = "?sd=%s&ed=%s" % (start, end)
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_context().new_page()

        page.goto(LOGIN_URL)
        page.get_by_role("textbox", name="Username / Email").fill(username)
        page.get_by_role("textbox", name="Password").fill(password)
        page.get_by_role("button", name="Sign in with email").click()
        page.wait_for_load_state("networkidle")
        if "/users/login" in page.url:
            sys.exit("Login was not accepted. Check VE_USERNAME and VE_PASSWORD.")

        if not open_store_manager(page, base + query + "&st="):
            page.goto(HUB)
            page.wait_for_load_state("networkidle")
            links = _describe_links(page)
            browser.close()
            sys.exit("Logged in, but could not get from the Hub into the Store Manager. "
                     "Nothing was published.\nLinks on the Hub home page:\n" + links)

        resp = page.context.request.get(base + "xl/" + query)
        body = resp.body()
        browser.close()

    if resp.status != 200 or not body.startswith(XLSX_MAGIC):
        sys.exit("Reached the Store Manager, but the Excel link did not return a file "
                 "(status %s). Nothing was published." % resp.status)
    return body


def main():
    start = os.environ.get("START_DATE", "").strip() or "07/01/2026"
    end = (date.today() + timedelta(days=1)).strftime("%m/%d/%Y")
    xlsx = download_export(need("VE_USERNAME"), need("VE_PASSWORD"), need("VE_STORE_ID"), start, end)
    summary = sales_core.summarize(xlsx)
    sales_core.write_outputs(
        summary, "public",
        metric=os.environ.get("METRIC", "").strip() or "total",
        top=os.environ.get("TOP_TEXT", "").strip() or "WAVEABLE",
        middle=os.environ.get("MIDDLE_TEXT", "").strip() or "SALES",
        width=int(os.environ.get("WIDTH", "").strip() or 64),
    )
    print("Published: %d orders, total $%.2f" % (summary["orders"], summary["total"]))


if __name__ == "__main__":
    main()
