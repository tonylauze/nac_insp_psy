"""Visiter l'application Streamlit pour éviter sa mise en veille.

Streamlit Community Cloud met une application en veille après 12 heures sans
visite. Ce script ouvre l'application dans un navigateur sans interface, clique
sur le bouton de réveil si elle est en veille, puis attend qu'elle soit chargée.
Il est lancé régulièrement par .github/workflows/keep-alive.yml.
"""

import os
import re
import sys

from playwright.sync_api import TimeoutError as PlaywrightTimeout
from playwright.sync_api import sync_playwright

APP_URL = os.environ.get("APP_URL", "https://nacinsppsy-zkfqmc9gx5jhqrkag7pvbt.streamlit.app/")
WAKE_BUTTON = re.compile(r"get this app back up", re.IGNORECASE)


def main():
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch()
        page = browser.new_page()
        page.goto(APP_URL, wait_until="domcontentloaded", timeout=120_000)
        page.wait_for_timeout(10_000)
        button = page.get_by_role("button", name=WAKE_BUTTON)
        if button.count():
            print("Application en veille : clic sur le bouton de réveil.")
            button.first.click()
        else:
            print("Application déjà éveillée.")
        # L'application est affichée dans un cadre ; on attend qu'elle soit chargée.
        app = page.frame_locator("iframe[title='streamlitApp']").locator("[data-testid='stApp']")
        try:
            app.wait_for(state="visible", timeout=240_000)
            page.wait_for_timeout(30_000)  # Laisser le premier calcul se terminer.
            print("Application chargée.")
            status = 0
        except PlaywrightTimeout:
            print("L'application ne s'est pas affichée dans le délai imparti.", file=sys.stderr)
            status = 1
        browser.close()
    return status


if __name__ == "__main__":
    sys.exit(main())
