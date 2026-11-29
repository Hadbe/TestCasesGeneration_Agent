"""Visit the live demo with a real browser so Streamlit Community Cloud sees
genuine activity (a plain HTTP request never opens the app's WebSocket
session, so it doesn't count), and auto-click through the "Zzzz" wake-up
screen if the app is already asleep."""

from playwright.sync_api import sync_playwright

URL = "https://tc-generation-agent.streamlit.app/"


def main():
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        page.goto(URL, timeout=60000)

        try:
            wake_button = page.get_by_text("Yes, get this app back up!")
            wake_button.wait_for(timeout=5000)
            wake_button.click()
            page.wait_for_timeout(15000)
        except Exception:
            pass

        page.wait_for_load_state("networkidle", timeout=60000)
        browser.close()


if __name__ == "__main__":
    main()
