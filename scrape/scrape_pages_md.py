"""Save documentation pages as Markdown: a list of pages, or a crawl from one start.

Microsoft Learn serves each page as Markdown when asked with `accept=text/markdown`, so its pages
are saved as served. Other sites are converted from HTML, which needs beautifulsoup4 and
markdownify. Each saved file starts with a comment naming the address it came from.

Examples:
    py scrape_pages_md.py --out ado-rest --view azure-devops-rest-7.0 \
        https://learn.microsoft.com/en-us/rest/api/azure/devops/git/annotated-tags/get
    py scrape_pages_md.py --out ado-rest --view azure-devops-rest-7.0 --from pages.txt
    py scrape_pages_md.py --out itop --depth 4 https://www.itophub.io/
"""

import argparse
import os
import re
import sys
import time
from urllib.parse import parse_qsl, urldefrag, urlencode, urljoin, urlparse, urlunparse

import requests

LEARN = "learn.microsoft.com"
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; DocsScraper/1.0)"}

session = requests.Session()
session.headers.update(HEADERS)


def normalize_url(url: str) -> str:
    """Return the address without its fragment and trailing slash."""
    url, _ = urldefrag(url)
    return url.rstrip("/")


def with_query(url: str, extra: dict[str, str]) -> str:
    """Return the address with the extra query values set."""
    parts = urlparse(url)
    query = dict(parse_qsl(parts.query))
    query.update(extra)
    return urlunparse(parts._replace(query=urlencode(query)))


def name_for(url: str, segments: int) -> str:
    """Return a file name from the address's last path segments, such as pull-requests-get-pull-requests.md."""
    path = [p for p in urlparse(url).path.split("/") if p]
    name = "-".join(path[-segments:]) if path else "index"
    return re.sub(r"[^\w\-.]+", "_", name) + ".md"


def learn_page(url: str, view: str | None) -> str:
    """Return a Microsoft Learn page as the Markdown Learn serves."""
    extra = {"accept": "text/markdown"}
    if view:
        extra["view"] = view
    response = session.get(with_query(url, extra), timeout=30)
    response.raise_for_status()
    # Learn starts the Markdown with a block of page metadata between two lines of ---.
    return re.sub(r"\A\s*---\n.*?\n---\n", "", response.text, count=1, flags=re.S)


def converted_page(url: str) -> tuple[str, list[str]]:
    """Return another site's page converted to Markdown, with the links it has."""
    from bs4 import BeautifulSoup
    from markdownify import markdownify

    response = session.get(url, timeout=30)
    response.raise_for_status()
    soup = BeautifulSoup(response.text, "html.parser")
    links = sorted({normalize_url(urljoin(response.url, a["href"].strip())) for a in soup.find_all("a", href=True)})
    for tag in soup(["script", "style", "nav", "header", "footer", "aside"]):
        tag.decompose()
    selectors = ["main", "article", ".content", "#content", ".wiki-content", ".page-content", ".documentation", ".docs-content"]
    element = next((soup.select_one(s) for s in selectors if soup.select_one(s)), None) or soup.body or soup
    return markdownify(str(element), heading_style="ATX"), links


def save(out: str, url: str, markdown: str, segments: int, overwrite: bool) -> str | None:
    """Write the page with its source comment; leave a file that exists unless overwrite is set."""
    os.makedirs(out, exist_ok=True)
    path = os.path.join(out, name_for(url, segments))
    if os.path.exists(path) and not overwrite:
        return None
    with open(path, "w", encoding="utf-8") as f:
        f.write(f"<!-- Source: {url} -->\n\n{markdown.strip()}\n")
    return path


def run(urls: list[str], args: argparse.Namespace) -> int:
    """Save each page, following links to the given depth on the same site; return the count of failures."""
    queue = [(normalize_url(u), 0) for u in urls]
    seen: set[str] = set()
    failed = 0
    while queue:
        url, depth = queue.pop(0)
        if url in seen:
            continue
        seen.add(url)
        try:
            source = url
            if urlparse(url).netloc == LEARN:
                markdown, links = learn_page(url, args.view), []
                source = with_query(url, {"view": args.view}) if args.view else url
            else:
                markdown, links = converted_page(url)
            path = save(args.out, source, markdown, args.segments, args.overwrite)
            print(f"saved   {path}" if path else f"exists  {name_for(url, args.segments)}, left as it is")
            if depth < args.depth:
                site = urlparse(url).netloc
                queue += [(link, depth + 1) for link in links if urlparse(link).netloc == site and link not in seen]
        except Exception as error:
            failed += 1
            print(f"FAILED  {url}: {error}", file=sys.stderr)
        time.sleep(args.delay)
    return failed


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("urls", nargs="*", help="pages to save")
    parser.add_argument("--from", dest="list_file", help="a file with one address on each line")
    parser.add_argument("--out", default="downloaded_docs", help="the folder the pages go in")
    parser.add_argument("--depth", type=int, default=0, help="link levels to follow on the same site; 0 saves the pages given alone")
    parser.add_argument("--view", help="Microsoft Learn's view, such as azure-devops-rest-7.0")
    parser.add_argument("--segments", type=int, default=2, help="path segments in a file's name")
    parser.add_argument("--delay", type=float, default=1.0, help="seconds between requests")
    parser.add_argument("--overwrite", action="store_true", help="write over a file that exists")
    args = parser.parse_args()
    urls = list(args.urls)
    if args.list_file:
        with open(args.list_file, encoding="utf-8") as f:
            urls += [line.strip() for line in f if line.strip() and not line.startswith("#")]
    if not urls:
        parser.error("give a page, or --from a file of pages")
    return 1 if run(urls, args) else 0


if __name__ == "__main__":
    sys.exit(main())
