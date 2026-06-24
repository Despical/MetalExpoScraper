from __future__ import annotations

import argparse
import csv
import hashlib
import html
import re
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from urllib.parse import urljoin, urlparse, urldefrag

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from urllib3.exceptions import InsecureRequestWarning


requests.packages.urllib3.disable_warnings(category=InsecureRequestWarning)


EXHIBITOR_URL = "https://www.metalexpo.com.tr/katilimci-listesi-2026"
DEFAULT_OUTPUT = Path("outputs/metalexpo_contacts.xlsx")
USER_AGENT = (
    "Mozilla/5.0 (compatible; MetalExpoContactScraper/1.0; "
    "+local research; polite rate limited)"
)

EMAIL_RE = re.compile(r"\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b", re.I)
PHONE_RE = re.compile(r"(?:\+|00)?\d[\d\s()./-]{7,}\d")
INVALID_EMAIL_PARTS = (
    "example",
    "domain.com",
    "email.com",
    "yourmail",
    "your-mail",
    "youremail",
)
CONTACT_KEYWORDS = (
    "contact",
    "contact-us",
    "iletisim",
    "kontak",
    "ulas",
    "bize-ulas",
    "bize-ulasin",
    "bizeulasin",
    "communication",
    "locations",
    "offices",
)
COMMON_CONTACT_PATHS = (
    "/iletisim",
    "/tr/iletisim",
    "/kurumsal/iletisim",
    "/contact",
    "/contact-us",
    "/en/contact",
    "/en/contact-us",
)
SOCIAL_HOST_PARTS = (
    "linkedin.com",
    "instagram.com",
    "facebook.com",
    "x.com",
    "twitter.com",
    "youtube.com",
)
FIELDNAMES = [
    "company_name",
    "website_url",
    "booth",
    "phones",
    "emails",
    "checked_urls",
    "status",
    "notes",
]
EXCEL_HEADERS = {
    "company_name": "Firma Adı",
    "website_url": "Website URL",
    "booth": "Stant",
    "phones": "Telefonlar",
    "emails": "E-posta Adresleri",
    "checked_urls": "Kontrol Edilen Sayfalar",
    "status": "Durum",
    "notes": "Notlar",
}
STATUS_LABELS = {
    "ok": "Bulundu",
    "no_contacts_found": "Bulunamadı",
    "fetch_error": "Siteye girilemedi",
    "skipped_social_url": "Sosyal medya linki",
    "skipped_unsupported_url": "Desteklenmeyen link",
}


@dataclass
class Exhibitor:
    name: str
    website_url: str
    booth: str


@dataclass
class FetchResult:
    url: str
    text: str
    status: str
    http_status: int | None = None
    error: str = ""


def collapse_spaces(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def ascii_fold(value: str) -> str:
    value = value.translate(str.maketrans({"ı": "i", "İ": "I", "ğ": "g", "Ğ": "G", "ü": "u", "Ü": "U", "ş": "s", "Ş": "S", "ö": "o", "Ö": "O", "ç": "c", "Ç": "C"}))
    normalized = unicodedata.normalize("NFKD", value)
    return normalized.encode("ascii", "ignore").decode("ascii").lower()


def clean_url(value: str, base_url: str = "") -> str:
    value = html.unescape(value or "").strip()
    if not value:
        return ""
    value = urljoin(base_url, value)
    value, _fragment = urldefrag(value)
    return value


def cache_path(cache_dir: Path, url: str) -> Path:
    digest = hashlib.sha256(url.encode("utf-8")).hexdigest()
    return cache_dir / f"{digest}.html"


def site_root_url(url: str) -> str:
    parsed = urlparse(url)
    if not parsed.scheme or not parsed.netloc:
        return url
    return f"{parsed.scheme}://{parsed.netloc}/"


def fetch(
    session: requests.Session,
    url: str,
    cache_dir: Path,
    use_cache: bool,
    cache_max_age_hours: float,
    timeout: int,
) -> FetchResult:
    cache_dir.mkdir(parents=True, exist_ok=True)
    cached = cache_path(cache_dir, url)
    cache_is_fresh = False
    if cached.exists():
        age_seconds = time.time() - cached.stat().st_mtime
        cache_is_fresh = cache_max_age_hours <= 0 or age_seconds <= cache_max_age_hours * 3600
    if use_cache and cached.exists() and cache_is_fresh:
        return FetchResult(url=url, text=cached.read_text(encoding="utf-8", errors="ignore"), status="cached")

    try:
        response = session.get(url, timeout=timeout, allow_redirects=True)
    except requests.exceptions.SSLError as ssl_exc:
        try:
            response = session.get(url, timeout=timeout, allow_redirects=True, verify=False)
            text = response.text
            if 200 <= response.status_code < 400:
                cached.write_text(text, encoding="utf-8")
            return FetchResult(
                url=response.url,
                text=text,
                status=f"http_{response.status_code}_ssl_unverified",
                http_status=response.status_code,
                error=f"SSL verification failed, retried without certificate verification: {ssl_exc}",
            )
        except requests.RequestException as exc:
            return FetchResult(url=url, text="", status="fetch_error", error=str(exc))
    except requests.RequestException as exc:
        return FetchResult(url=url, text="", status="fetch_error", error=str(exc))

    try:
        text = response.text
        if 200 <= response.status_code < 400:
            cached.write_text(text, encoding="utf-8")
        return FetchResult(url=response.url, text=text, status=f"http_{response.status_code}", http_status=response.status_code)
    except requests.RequestException as exc:
        return FetchResult(url=response.url, text="", status="fetch_error", http_status=response.status_code, error=str(exc))


def parse_exhibitors(page_html: str, page_url: str) -> list[Exhibitor]:
    soup = BeautifulSoup(page_html, "html.parser")
    exhibitors: list[Exhibitor] = []

    for box in soup.select(".katilimci-box"):
        link = box.find("a", href=True)
        if not link:
            continue
        texts = [collapse_spaces(node.get_text(" ", strip=True)) for node in box.select(".katilimci-text .text")]
        name = texts[0] if texts else collapse_spaces(link.get_text(" ", strip=True))
        booth = texts[1] if len(texts) > 1 else ""
        website_url = clean_url(link["href"], page_url)
        if name and website_url:
            exhibitors.append(Exhibitor(name=name, website_url=website_url, booth=booth))

    return exhibitors


def host_without_www(url: str) -> str:
    host = urlparse(url).netloc.lower()
    return host[4:] if host.startswith("www.") else host


def same_site(url: str, base_url: str) -> bool:
    url_host = host_without_www(url)
    base_host = host_without_www(base_url)
    return bool(url_host and base_host and (url_host == base_host or url_host.endswith("." + base_host)))


def unsupported_url(url: str) -> bool:
    parsed = urlparse(url)
    if parsed.scheme not in {"http", "https"}:
        return True
    lower_path = parsed.path.lower()
    return lower_path.endswith((".pdf", ".jpg", ".jpeg", ".png", ".gif", ".webp", ".zip", ".rar"))


def social_url(url: str) -> bool:
    host = host_without_www(url)
    return any(part in host for part in SOCIAL_HOST_PARTS)


def find_contact_urls(page_html: str, page_url: str, limit: int) -> list[str]:
    soup = BeautifulSoup(page_html, "html.parser")
    urls: list[str] = []

    def add(candidate: str) -> None:
        candidate = clean_url(candidate, page_url)
        if candidate and same_site(candidate, page_url) and not unsupported_url(candidate) and candidate not in urls:
            urls.append(candidate)

    for link in soup.find_all("a", href=True):
        label = ascii_fold(" ".join([link.get("href", ""), link.get_text(" ", strip=True)]))
        if any(keyword in label for keyword in CONTACT_KEYWORDS):
            add(link["href"])
        if len(urls) >= limit:
            return urls[:limit]

    parsed = urlparse(page_url)
    root = f"{parsed.scheme}://{parsed.netloc}"
    for path in COMMON_CONTACT_PATHS:
        add(root + path)
        if len(urls) >= limit:
            break

    return urls[:limit]


def visible_text(page_html: str) -> str:
    soup = BeautifulSoup(page_html, "html.parser")
    for node in soup(["script", "style", "noscript", "svg"]):
        node.decompose()
    return collapse_spaces(soup.get_text(" ", strip=True))


def extract_emails(page_html: str) -> set[str]:
    soup = BeautifulSoup(page_html, "html.parser")
    raw_parts = [page_html, visible_text(page_html)]
    for link in soup.find_all("a", href=True):
        href = html.unescape(link["href"])
        if href.lower().startswith("mailto:"):
            raw_parts.append(href.split(":", 1)[1].split("?", 1)[0])

    emails = set()
    for raw in raw_parts:
        for match in EMAIL_RE.findall(html.unescape(raw)):
            email = match.strip(".,;:()[]{}<>").lower()
            if valid_email(email):
                emails.add(email)
    return emails


def valid_email(email: str) -> bool:
    if email.endswith((".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg")):
        return False
    return not any(part in email for part in INVALID_EMAIL_PARTS)


def normalize_phone(raw: str, allow_generic: bool = False) -> str:
    raw = html.unescape(raw)
    prefix_plus = raw.strip().startswith("+")
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("00"):
        digits = digits[2:]
        prefix_plus = True
    if digits.startswith("900") and len(digits) == 13:
        digits = "90" + digits[3:]
    if digits.startswith("90") and len(digits) == 12:
        return "+" + digits
    if digits.startswith("0") and len(digits) == 11:
        return "+90" + digits[1:]
    if len(digits) == 10 and digits[0] in {"2", "3", "4", "5", "8"}:
        return "+90" + digits
    if prefix_plus and 8 <= len(digits) <= 15:
        return "+" + digits
    if allow_generic and 8 <= len(digits) <= 15:
        return digits
    return ""


def extract_phones(page_html: str) -> set[str]:
    soup = BeautifulSoup(page_html, "html.parser")
    phones: set[str] = set()

    for link in soup.find_all("a", href=True):
        href = html.unescape(link["href"])
        if href.lower().startswith("tel:"):
            normalized = normalize_phone(href.split(":", 1)[1], allow_generic=True)
            if normalized:
                phones.add(normalized)

    text = visible_text(page_html)
    for candidate in PHONE_RE.findall(text):
        normalized = normalize_phone(candidate)
        if normalized:
            phones.add(normalized)
    return phones


def scrape_company(
    exhibitor: Exhibitor,
    session: requests.Session,
    cache_dir: Path,
    use_cache: bool,
    cache_max_age_hours: float,
    timeout: int,
    contact_page_limit: int,
) -> dict[str, str]:
    row = {
        "company_name": exhibitor.name,
        "website_url": exhibitor.website_url,
        "booth": exhibitor.booth,
        "phones": "",
        "emails": "",
        "checked_urls": "",
        "status": "",
        "notes": "",
    }

    if unsupported_url(exhibitor.website_url):
        row["status"] = "skipped_unsupported_url"
        return row
    if social_url(exhibitor.website_url):
        row["status"] = "skipped_social_url"
        row["notes"] = "Listing URL is a social media profile, not a company website."
        return row

    first = fetch(session, exhibitor.website_url, cache_dir, use_cache, cache_max_age_hours, timeout)
    checked = [first.url]
    root_url = site_root_url(exhibitor.website_url)
    should_try_root = (
        root_url != exhibitor.website_url
        and (not first.text or (first.http_status is not None and first.http_status >= 400))
    )
    if should_try_root:
        root = fetch(session, root_url, cache_dir, use_cache, cache_max_age_hours, timeout)
        checked.append(root.url)
        if root.text and (root.http_status is None or root.http_status < 400):
            first = root

    if not first.text:
        row["checked_urls"] = " | ".join(checked)
        row["status"] = first.status
        row["notes"] = first.error
        return row

    pages: list[tuple[str, str]] = [(first.url, first.text)]
    contact_urls = find_contact_urls(first.text, first.url, contact_page_limit)
    for contact_url in contact_urls:
        if contact_url == first.url:
            continue
        result = fetch(session, contact_url, cache_dir, use_cache, cache_max_age_hours, timeout)
        checked.append(result.url)
        if result.text:
            pages.append((result.url, result.text))

    emails: set[str] = set()
    phones: set[str] = set()
    for _url, page_html in pages:
        emails.update(extract_emails(page_html))
        phones.update(extract_phones(page_html))

    row["phones"] = "; ".join(sorted(phones))
    row["emails"] = "; ".join(sorted(emails))
    row["checked_urls"] = " | ".join(dict.fromkeys(checked))
    row["status"] = "ok" if emails or phones else "no_contacts_found"
    return row


def excel_multiline(value: str) -> str:
    return value.replace("; ", "\n").replace(" | ", "\n")


def write_csv(rows: Iterable[dict[str, str]], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=FIELDNAMES)
        writer.writeheader()
        for row in rows:
            writer.writerow(row)


def write_excel(rows: Iterable[dict[str, str]], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Metal Expo Contacts"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    link_font = Font(color="0563C1", underline="single")
    status_fills = {
        "ok": PatternFill("solid", fgColor="E2F0D9"),
        "no_contacts_found": PatternFill("solid", fgColor="FCE4D6"),
        "fetch_error": PatternFill("solid", fgColor="F4CCCC"),
        "skipped_social_url": PatternFill("solid", fgColor="FFF2CC"),
        "skipped_unsupported_url": PatternFill("solid", fgColor="FFF2CC"),
    }

    for column_index, field in enumerate(FIELDNAMES, start=1):
        cell = sheet.cell(row=1, column=column_index, value=EXCEL_HEADERS[field])
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_index, row in enumerate(rows, start=2):
        for column_index, field in enumerate(FIELDNAMES, start=1):
            value = row.get(field, "")
            if field in {"phones", "emails", "checked_urls"}:
                value = excel_multiline(value)
            if field == "status":
                value = STATUS_LABELS.get(value, value)

            cell = sheet.cell(row=row_index, column=column_index, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)

            if field == "website_url" and value.startswith(("http://", "https://")):
                cell.hyperlink = value
                cell.font = link_font
            if field == "status":
                status_fill = status_fills.get(row.get("status", ""))
                if status_fill:
                    cell.fill = status_fill

    widths = {
        "A": 28,
        "B": 36,
        "C": 18,
        "D": 24,
        "E": 34,
        "F": 46,
        "G": 20,
        "H": 42,
    }
    for column_letter, width in widths.items():
        sheet.column_dimensions[column_letter].width = width

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(FIELDNAMES))}{max(sheet.max_row, 1)}"
    sheet.row_dimensions[1].height = 24
    for row_number in range(2, sheet.max_row + 1):
        sheet.row_dimensions[row_number].height = 52

    workbook.save(output_path)


def write_rows(rows: Iterable[dict[str, str]], output_path: Path) -> None:
    rows = list(rows)
    if output_path.suffix.lower() == ".csv":
        write_csv(rows, output_path)
    else:
        write_excel(rows, output_path)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Scrape Metal Expo exhibitor contacts.")
    parser.add_argument("--source-url", default=EXHIBITOR_URL)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--limit", type=int, default=0, help="Maximum exhibitors to process. 0 means all.")
    parser.add_argument("--start", type=int, default=0, help="Skip this many exhibitors from the beginning.")
    parser.add_argument("--delay", type=float, default=2.0, help="Seconds to wait between company websites.")
    parser.add_argument("--timeout", type=int, default=25)
    parser.add_argument("--contact-pages", type=int, default=3)
    parser.add_argument("--cache-dir", type=Path, default=Path(".cache/html"))
    parser.add_argument(
        "--cache-max-age-hours",
        type=float,
        default=24,
        help="Reuse cached pages this many hours. 0 means never expire.",
    )
    parser.add_argument("--fresh", action="store_true", help="Ignore cached HTML.")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT, "Accept-Language": "tr,en;q=0.8"})

    source = fetch(
        session,
        args.source_url,
        args.cache_dir,
        not args.fresh,
        args.cache_max_age_hours,
        args.timeout,
    )
    if not source.text:
        print(f"Could not fetch exhibitor list: {source.error}")
        return 1

    exhibitors = parse_exhibitors(source.text, source.url)
    selected = exhibitors[args.start :]
    if args.limit > 0:
        selected = selected[: args.limit]

    print(f"Found {len(exhibitors)} exhibitors. Processing {len(selected)}.")
    rows: list[dict[str, str]] = []
    for index, exhibitor in enumerate(selected, start=args.start + 1):
        print(f"[{index}/{len(exhibitors)}] {exhibitor.name} - {exhibitor.website_url}")
        rows.append(
            scrape_company(
                exhibitor=exhibitor,
                session=session,
                cache_dir=args.cache_dir,
                use_cache=not args.fresh,
                cache_max_age_hours=args.cache_max_age_hours,
                timeout=args.timeout,
                contact_page_limit=args.contact_pages,
            )
        )
        write_rows(rows, args.output)
        if args.delay > 0 and index != args.start + len(selected):
            time.sleep(args.delay)

    print(f"Wrote {len(rows)} rows to {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
