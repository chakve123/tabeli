import os
import json
import time
import base64
from pathlib import Path
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# მომხმარებელი/პაროლი კოდში აღარ წერია:
#  - ვებ-ფორმიდან (app.py) გადმოეცემა პირდაპირ get_token(user, pwd)-ს
#  - ბრძანების ხაზიდან: გარემოს ცვლადები MW_USER და MW_PASS, ან token.txt-ში შენახული ტოკენი

LOGIN_URL = "https://minwage.moh.gov.ge/"
TOKEN_FILE = Path(__file__).resolve().parent / "token.txt"
LOGIN_TIMEOUT_MS = 20000      # რამდენ ხანს ველოდოთ ტოკენს ლოგინის შემდეგ
EXPIRY_MARGIN_SEC = 300       # ვადის გასვლამდე 5 წუთით ადრე უკვე ახალს ვიღებთ


def _token_exp(token):
    """JWT ტოკენიდან ამოიღებს ვადის გასვლის დროს (unix timestamp). თუ ვერ წაიკითხა → None."""
    try:
        payload = token.split(".")[1]
        payload += "=" * (-len(payload) % 4)  # base64 padding
        data = json.loads(base64.urlsafe_b64decode(payload))
        return int(data["exp"])
    except Exception:
        return None


def _is_valid(token):
    exp = _token_exp(token)
    return exp is not None and exp - EXPIRY_MARGIN_SEC > time.time()


def _load_saved_token():
    if TOKEN_FILE.exists():
        token = TOKEN_FILE.read_text(encoding="utf-8").strip()
        if token and _is_valid(token):
            return token
    return None


def login(user, pwd, headless=True):
    """ბრაუზერით შედის საიტზე და აბრუნებს ახალ ტოკენს."""
    if not user or not pwd:
        raise RuntimeError("❌ მომხმარებელი და პაროლი აუცილებელია.")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        try:
            page = browser.new_page()
            page.goto(LOGIN_URL, wait_until="domcontentloaded")

            page.locator('#ავტორიზაცია_userName').fill(user)
            page.locator('#ავტორიზაცია_password').fill(pwd)
            page.locator('button[type="submit"]').click()

            try:
                page.wait_for_function(
                    "() => localStorage.getItem('token')",
                    timeout=LOGIN_TIMEOUT_MS,
                )
            except PlaywrightTimeoutError:
                raise RuntimeError(
                    f"❌ ავტორიზაცია ვერ მოხერხდა: {LOGIN_TIMEOUT_MS // 1000} წამში ტოკენი არ გამოჩნდა. "
                    "შეამოწმე მომხმარებელი/პაროლი ან ინტერნეტ კავშირი."
                ) from None

            token = page.evaluate("localStorage.getItem('token')")
        finally:
            browser.close()

    if not token:
        raise RuntimeError("❌ ავტორიზაცია ვერ მოხერხდა: ტოკენი ცარიელია.")
    return token


def get_token(force_login=False, headless=True):
    """
    ბრძანების ხაზისთვის (test.py / callmethod.py / verify.py):
    token.txt-ში შენახული ვარგისი ტოკენი, ან ლოგინი MW_USER / MW_PASS გარემოს ცვლადებით.
    """
    if not force_login:
        token = _load_saved_token()
        if token:
            return token

    user, pwd = os.getenv("MW_USER"), os.getenv("MW_PASS")
    if not user or not pwd:
        raise RuntimeError(
            "❌ შენახული ტოკენი ვადაგასულია. გამოიყენე ვებ-ფორმა (start.bat), "
            "ან მიუთითე გარემოს ცვლადები MW_USER და MW_PASS."
        )
    token = login(user, pwd, headless=headless)
    TOKEN_FILE.write_text(token, encoding="utf-8")
    return token


if __name__ == "__main__":
    t = get_token()
    exp = _token_exp(t)
    print("✅ ტოკენი მიღებულია.")
    if exp:
        print("ვარგისია:", time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(exp)), "-მდე")
