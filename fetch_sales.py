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
import sys
from datetime import date, timedelta

from playwright.sync_api import sync_playwright

import sales_core

LOGIN_URL = "https://identity.veinternational.org/v1/users/login?next=/v1/apps/hub"
PORTAL = "https://portal.veinternational.org"
XLSX_MAGIC = b"PK"  # every .xlsx file starts with these two bytes


def need(name):
    value = os.environ.get(name, "").strip()
    if not value:
        sys.exit("Missing setting: " + name)
    return value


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

        # Open the sales page in the browser first so the portal can set its own
        # session cookie, then fetch the Excel link with that same session.
        page.goto(base + query + "&st=")
        page.wait_for_load_state("networkidle")
        resp = page.context.request.get(base + "xl/" + query)
        body = resp.body()
        where = page.url.split("?")[0]
        browser.close()

    if resp.status != 200 or not body.startswith(XLSX_MAGIC):
        sys.exit("Logged in, but the portal did not return the Excel file "
                 "(status %s, ended up at %s). The Hub-to-portal hop may need "
                 "an extra step; nothing was published." % (resp.status, where))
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
