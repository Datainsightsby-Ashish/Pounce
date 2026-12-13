"""Fills a company career-page form. It NEVER clicks Submit.
Do not use it on LinkedIn, Naukri or Indeed."""
import json
import re
import sys
from pathlib import Path
from urllib.parse import urlparse

from playwright.sync_api import sync_playwright

BLOCKED = ("linkedin.com", "naukri.com", "indeed.com")
HERE = Path(__file__).resolve().parent

# detail name in my_details.json -> words that may label the box on the form
FIELDS = {
    "first_name": r"first name",
    "last_name": r"last name|surname",
    "full_name": r"^\W*(full )?name\b",
    "email": r"e-?mail",
    "phone": r"phone|mobile",
    "linkedin": r"linkedin",
    "current_company": r"current (company|employer)",
    "location": r"current location|^\W*location\b|city",
    "notice_period": r"notice period",
    "current_ctc": r"current (ctc|salary|compensation)",
    "expected_ctc": r"expected (ctc|salary|compensation)",
}


def blocked(url):
    host = (urlparse(url).hostname or "").lower()
    return any(host == site or host.endswith("." + site) for site in BLOCKED)


def fill(page, details, resume):
    done = []
    for key, pattern in FIELDS.items():
        value = str(details.get(key, "")).strip()
        if not value:
            continue
        boxes = page.get_by_label(re.compile(pattern, re.I))
        for i in range(boxes.count()):
            box = boxes.nth(i)
            try:
                kind = (box.get_attribute("type") or "text").lower()
                if kind in ("file", "checkbox", "radio") or not box.is_editable():
                    continue
                if box.input_value():
                    continue
                box.fill(value)
                done.append(key)
                break
            except Exception:
                continue  # not a text box; leave it for you
    uploads = page.locator("input[type=file]")
    if uploads.count():
        uploads.first.set_input_files(str(resume))
        done.append("resume")
    return done


def main():
    details = json.loads((HERE / "my_details.json").read_text(encoding="utf-8-sig"))
    url = input("Paste the application page link: ").strip()
    if not url.lower().startswith("http") or blocked(url):
        sys.exit("Please use a company career page link (not LinkedIn, Naukri or Indeed).")
    resume = Path(input("Drag your resume file here and press Enter: ").strip().strip('"\''))
    if not resume.is_file():
        sys.exit("I cannot find that resume file.")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.goto(url)
        input("When you can see the form boxes, press Enter here...")
        if blocked(page.url):
            browser.close()
            sys.exit("This page moved to a job portal. Please apply there yourself.")
        done = fill(page, details, resume)
        print("Filled:", ", ".join(done) or "nothing (fill this one by hand)")
        print("Now check every box, answer the rest, and click Submit yourself.")
        input("Press Enter here only AFTER you have finished, to close the browser...")
        browser.close()


if __name__ == "__main__":
    main()
