"""Write INDEX.md for a folder of converted books, one table per topic folder.

Each row gives the book, its Markdown file, its image links and how many are
broken, and the source files (PDF, EPUB, DOCX) beside it. Books whose names
match after case and punctuation are dropped are listed as possible duplicates.

Usage: python books_index.py <books folder>
"""
import os
import re
import sys
from collections import defaultdict
from pathlib import Path

LINK = re.compile(r'\]\(([^)\s]+\.(?:png|jpe?g|gif|svg|webp))\)|src="([^"]+\.(?:png|jpe?g|gif|svg|webp))"', re.I)
SOURCES = {".pdf", ".epub", ".docx"}


def key(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", name.lower())


def title(stem: str) -> str:
    return re.sub(r"\s+", " ", stem.replace("_", " ")).strip()


def main() -> None:
    if len(sys.argv) != 2:
        print("Usage: python books_index.py <books folder>")
        sys.exit(1)
    root = Path(sys.argv[1]).resolve()
    topics = defaultdict(list)
    by_key = defaultdict(list)

    for md in sorted(root.rglob("*.md")):
        rel = md.relative_to(root)
        if "images" in rel.parts or rel.name == "INDEX.md" or len(rel.parts) < 2:
            continue
        text = md.read_text(encoding="utf-8", errors="ignore")
        links = [a or b for a, b in LINK.findall(text) if not (a or b).startswith("http")]
        broken = sum(not (md.parent / l).exists() for l in links)
        sources = sorted(
            p.name for p in md.parent.iterdir()
            if p.suffix.lower() in SOURCES and key(p.stem) == key(md.stem)
        )
        topic = rel.parts[0]
        topics[topic].append((title(md.stem), rel.as_posix(), len(links), broken, sources))
        by_key[key(md.stem)].append(rel.as_posix())

    out = ["# Books", "", "Each topic folder's books, with their image links and source files. "
           "`books_index.py` in the pubs repository writes this page.", ""]
    total = sum(len(v) for v in topics.values())
    out += [f"Books: {total}. Topics: {len(topics)}.", ""]
    for topic in sorted(topics, key=str.lower):
        out += [f"## {topic}", "", "| Book | File | Images | Broken | Source |", "| --- | --- | --- | --- | --- |"]
        for t, rel, n, broken, sources in sorted(topics[topic], key=lambda r: r[0].lower()):
            link = rel.replace(" ", "%20")
            out.append(f"| {t} | [{rel.split('/', 1)[1]}]({link}) | {n} | {broken or ''} | {', '.join(sources)} |")
        out.append("")

    dups = [v for v in by_key.values() if len(v) > 1]
    out += ["## Possible Duplicates", ""]
    out += [f"- {', '.join(v)}" for v in dups] or ["None found."]
    out.append("")
    (root / "INDEX.md").write_text("\n".join(out), encoding="utf-8")
    broken_books = sum(1 for v in topics.values() for r in v if r[3])
    print(f"{total} books in {len(topics)} topics, {broken_books} with broken image links, {len(dups)} possible duplicates")


if __name__ == "__main__":
    main()
