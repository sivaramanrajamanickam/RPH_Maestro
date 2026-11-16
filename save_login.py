"""Run ONCE on your laptop (and again whenever the GitHub run says login is required).

It opens the same Chrome profile your bot already uses, lets you confirm you are
logged in, then writes auth.b64 - paste its contents into the GitHub secret AUTH_STATE_B64.
"""
import base64
import gzip
from importlib import import_module
from pathlib import Path

try:
    sync_playwright = import_module("playwright.sync_api").sync_playwright
except ModuleNotFoundError as exc:
    raise SystemExit("Playwright is required. Install it with: python -m pip install playwright") from exc

APP_URL = "https://www.appsheet.com/start/4b240be1-4ccd-4180-bc86-cdb4d57d6871"
PROFILE_DIR = Path("profiles/erph_session").resolve()

with sync_playwright() as p:
    ctx = p.chromium.launch_persistent_context(
        user_data_dir=str(PROFILE_DIR), channel="chrome", headless=False,
        viewport={"width": 1440, "height": 900},
        args=["--disable-blink-features=AutomationControlled"],
    )
    page = ctx.pages[0] if ctx.pages else ctx.new_page()
    page.goto(APP_URL)
    input("Make sure you can see the MY eRPH screen (logged in), then press ENTER here...")
    ctx.storage_state(path="auth.json")
    ctx.close()

packed = base64.b64encode(gzip.compress(Path("auth.json").read_bytes())).decode()
Path("auth.b64").write_text(packed)
print(f"\nSaved auth.b64 ({len(packed)} chars). GitHub secrets allow 48,000 max.")
if len(packed) > 48000:
    print("WARNING: too large for a GitHub secret.")
print("Open auth.b64, copy everything, and paste it into the secret AUTH_STATE_B64.")
