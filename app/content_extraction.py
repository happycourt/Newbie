from typing import Tuple
import requests
from bs4 import BeautifulSoup


def fetch_and_extract_url(url: str, timeout: int = 20) -> Tuple[str, str]:
    resp = requests.get(url, timeout=timeout, headers={
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36"
    })
    resp.raise_for_status()
    html = resp.text
    soup = BeautifulSoup(html, "html.parser")

    # Title
    title = soup.title.string.strip() if soup.title and soup.title.string else url

    # Drop script/style/nav/header/footer
    for tag in soup(["script", "style", "nav", "header", "footer", "noscript"]):
        tag.decompose()

    # Prefer article/main content
    candidate = soup.find("article") or soup.find("main") or soup.body or soup

    texts = []
    for elem in candidate.find_all(["h1", "h2", "h3", "p", "li"]):
        text = elem.get_text(" ", strip=True)
        if text:
            texts.append(text)

    content = "\n\n".join(texts).strip()
    if not content:
        content = soup.get_text("\n", strip=True)

    return title, content