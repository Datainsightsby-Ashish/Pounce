import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
import fill_form  # noqa: E402
from playwright.sync_api import sync_playwright  # noqa: E402

LABELS = ["First Name *", "Last Name *", "Email *", "Phone", "LinkedIn Profile", "Notice period"]
HTML = ('<form onsubmit="window.sent=1">'
        + "".join(f"<label>{x} <input></label>" for x in LABELS)
        + '<label>Company name <input id="c"></label>'
        + "<label>Resume <input type=file></label><button>Submit</button></form>")
DETAILS = dict(first_name="Asha", last_name="Test", full_name="Asha Test", email="a@b.com",
               phone="999", linkedin="in/a", notice_period="30 days")

with tempfile.TemporaryDirectory() as folder, sync_playwright() as p:
    resume = Path(folder) / "resume.pdf"
    resume.write_text("practice file")
    browser = p.chromium.launch()
    page = browser.new_page()
    page.set_content(HTML)
    assert len(fill_form.fill(page, DETAILS, resume)) == 7
    assert page.locator("#c").input_value() == ""      # unknown box left alone
    assert not page.evaluate("window.sent || 0")        # never submits
    browser.close()

assert fill_form.blocked("https://www.naukri.com/x")
assert not fill_form.blocked("https://boards.greenhouse.io/z")
print("form filler: all checks passed")
