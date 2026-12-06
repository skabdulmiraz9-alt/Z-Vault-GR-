"""Admin panel এ লগইন করে User ID দিয়ে সার্চ → নাম বের করে।"""
import os, re, time
from urllib.parse import urljoin, urlparse
import requests
from bs4 import BeautifulSoup
try:
    import lxml  # noqa: F401
    PARSER = "lxml"
except ImportError:
    PARSER = "html.parser"

USERS_URL = os.getenv("ADMIN_USERS_URL", "")          # না দিলে লগইনের পর অটো খুঁজবে
SEARCH_PARAM = os.getenv("ADMIN_SEARCH_PARAM", "")    # না দিলে ফর্ম থেকে অটো ধরবে
DEBUG_DIR = os.getenv("DEBUG_DIR", "debug")
UA = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/124 Safari/537.36"}


class AdminError(Exception):
    pass


def normalize_url(url):
    """Accepts 'site.com/admin/login' or a full URL; returns a clean https URL or raises AdminError."""
    u = (url or "").strip()
    if not u:
        raise AdminError("Enter the Admin Panel URL")
    if "://" not in u:
        u = "https://" + u
    p = urlparse(u)
    if p.scheme not in ("http", "https") or not p.netloc or "." not in p.netloc:
        raise AdminError("The Admin Panel URL is not valid. Example: https://www.website.com/administrator/login")
    return u


class AdminClient:
    def __init__(self, email, password, url=None):
        self.email, self.password = email, password
        self.login_url = normalize_url(url)
        p = urlparse(self.login_url)
        self.base = f"{p.scheme}://{p.netloc}"
        path = p.path.rstrip("/")
        # admin area prefix: the login path without its trailing "/login" (e.g. /administrator)
        self.prefix = re.sub(r"/(login|signin|sign-in)$", "", path, flags=re.I)
        self.s = requests.Session(); self.s.headers.update(UA)
        self.users_url = USERS_URL; self.param = SEARCH_PARAM; self.method = "get"
        self.cache = {}

    def _dump(self, name, html):
        os.makedirs(DEBUG_DIR, exist_ok=True)
        open(os.path.join(DEBUG_DIR, name), "w", encoding="utf-8").write(html)

    # ---------- লগইন ----------
    def login(self):
        r = self.s.get(self.login_url, timeout=30)
        soup = BeautifulSoup(r.text, PARSER)
        pw = soup.find("input", {"type": "password"})
        if not pw:
            self._dump("login_page.html", r.text)
            raise AdminError("Password field not found on the login form (see debug/login_page.html)")
        form = pw.find_parent("form")
        data = {}
        for i in form.find_all(["input", "select", "textarea"]):
            if i.get("name"):
                data[i["name"]] = i.get("value", "")
        data[pw["name"]] = self.password
        user_in = next((i for i in form.find_all("input")
                        if i.get("name") and i.get("type", "text") in ("email", "text")), None)
        if not user_in:
            raise AdminError("Email field not found on the login form")
        data[user_in["name"]] = self.email
        action = urljoin(r.url, form.get("action") or r.url)
        r2 = self.s.post(action, data=data, timeout=30, allow_redirects=True)
        if BeautifulSoup(r2.text, PARSER).find("input", {"type": "password"}):
            self._dump("login_failed.html", r2.text)
            raise AdminError("Login failed. Are the email and password correct? (This method does not work with reCAPTCHA or 2FA.)")
        self._landing = r2

    # ---------- Users পেজ ও সার্চ ফর্ম ----------
    def _find_users_page(self):
        cands = [self.users_url] if self.users_url else []
        cands += [self.base + self.prefix + p for p in ("/users", "/user", "/users/list")]
        cands += [self.base + p for p in ("/administrator/users", "/admin/users")]
        soup = BeautifulSoup(self._landing.text, PARSER)
        cands += [urljoin(self._landing.url, a["href"]) for a in soup.find_all("a", href=True)
                  if re.search(r"/users?/?$", a["href"])]
        for u in cands:
            r = self.s.get(u, timeout=30)
            if r.status_code == 200 and "User ID" in r.text:
                self.users_url = r.url
                self._detect_search(r)
                return
        self._dump("landing.html", self._landing.text)
        raise AdminError("Users page not found. Set ADMIN_USERS_URL.")

    def _detect_search(self, resp):
        if self.param:
            return
        soup = BeautifulSoup(resp.text, PARSER)
        inp = soup.find("input", placeholder=re.compile("User ID", re.I)) or soup.find("input", {"type": "search"})
        if inp and inp.get("name"):
            self.param = inp["name"]
            form = inp.find_parent("form")
            if form:
                self.method = (form.get("method") or "get").lower()
                self.users_url = urljoin(resp.url, form.get("action") or resp.url)
        else:
            self.param = "search"

    @staticmethod
    def _parse(html, uid):
        soup = BeautifulSoup(html, PARSER)
        for t in soup.find_all("table"):
            heads = [th.get_text(strip=True).lower() for th in t.find_all("th")]
            if "name" not in heads or "user id" not in heads:
                continue
            ni, ui = heads.index("name"), heads.index("user id")
            for tr in t.find_all("tr"):
                tds = tr.find_all("td")
                if len(tds) <= max(ni, ui):
                    continue
                if re.sub(r"\D", "", tds[ui].get_text()) == str(uid):
                    return tds[ni].get_text(" ", strip=True)
        return None

    def get_name(self, uid, retries=3):
        uid = str(uid)
        if uid in self.cache:
            return self.cache[uid]
        if not self.users_url:
            self._find_users_page()
        name = None
        for a in range(retries):
            try:
                if self.method == "post":
                    r = self.s.post(self.users_url, data={self.param: uid}, timeout=30)
                else:
                    r = self.s.get(self.users_url, params={self.param: uid}, timeout=30)
                if BeautifulSoup(r.text, PARSER).find("input", {"type": "password"}):
                    self.login()  # সেশন শেষ হলে আবার লগইন
                    continue
                name = self._parse(r.text, uid)
                if name is None and not os.path.exists(os.path.join(DEBUG_DIR, "search_sample.html")):
                    self._dump("search_sample.html", r.text)
                break
            except requests.RequestException:
                time.sleep(2 * (a + 1))
        self.cache[uid] = name
        return name
