import shutil
import sys
import subprocess
from pathlib import Path

from epub_to_md import link_safe, write_cleanup_filter

SUPPORTED_PANDOC_EXTENSIONS = {".docx", ".pptx", ".xlsx", ".xlsm", ".csv", ".epub"}
SUPPORTED_PDF_EXTENSION = ".pdf"

def flat_base_name(rel_path: Path) -> str:
    # Flatten without creating output subfolders.
    # Example: input/subdir/My File.pptx -> "subdir__My File"
    return "__".join(rel_path.with_suffix("").parts)


def convert_with_pandoc(
    input_file: Path,
    output_file: Path,
    *,
    extract_media_rel: str | None = None,
    from_format: str | None = None,
    workdir: Path | None = None,
    lua_filter: Path | None = None,
) -> None:
    cmd = [
        "pandoc",
        str(input_file),
        "-o",
        str(output_file),
        "--wrap=none",
    ]

    if from_format:
        cmd.append(f"--from={from_format}")

    if lua_filter:
        cmd.append(f"--lua-filter={lua_filter}")

    if extract_media_rel:
        # Pass a *relative* path so markdown image links also stay relative.
        cmd.append(f"--extract-media={extract_media_rel}")

    result = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        cwd=str(workdir) if workdir else None,
    )

    if result.returncode != 0:
        raise RuntimeError(
            f"Pandoc failed for {input_file.name}:\n{result.stderr.strip()}"
        )


def flatten_extracted_media(
    extract_dir: Path,
    md_path: Path,
    *,
    images_root: Path,
    extract_base_rel: str,
    file_prefix: str,
) -> None:
    """
    Move all extracted media into `images_root/<file_prefix>/` (one folder per
    file, no deeper subfolders) and rewrite the markdown image URLs to point to
    the new locations.
    """
    if not extract_dir.exists():
        return

    file_images_dir = images_root / file_prefix

    mapping: dict[str, str] = {}
    any_files = False

    for src_file in extract_dir.rglob("*"):
        if not src_file.is_file():
            continue
        any_files = True
        file_images_dir.mkdir(parents=True, exist_ok=True)
        rel = src_file.relative_to(extract_dir)
        dest_name = link_safe("__".join(rel.parts))
        dest_path = file_images_dir / dest_name

        if dest_path.exists():
            # Avoid overwriting.
            i = 1
            while True:
                alt = file_images_dir / f"{dest_name}__dup{i}"
                if not alt.exists():
                    dest_path = alt
                    break
                i += 1

        shutil.move(str(src_file), str(dest_path))

        old_posix = f"{extract_base_rel}/{rel.as_posix()}"
        old_win = f"{extract_base_rel}\\{'\\'.join(rel.parts)}"
        new_rel_url = f"images/{file_prefix}/{dest_path.name}"
        mapping[old_posix] = new_rel_url
        mapping[old_win] = new_rel_url

    if any_files:
        md_text = md_path.read_text(encoding="utf-8")
        for old, new in mapping.items():
            md_text = md_text.replace(old, new)
        md_path.write_text(md_text, encoding="utf-8")

    shutil.rmtree(extract_dir, ignore_errors=True)


def pdf_to_markdown(
    pdf_path: Path,
    output_path: Path,
    images_root: Path,
    *,
    file_prefix: str,
) -> None:
    # PyMuPDF provides either:
    # - `import pymupdf` (preferred in newer versions)
    # - `import fitz` (older versions; still works)
    try:
        import pymupdf  # type: ignore

        doc = pymupdf.open(str(pdf_path))
    except ModuleNotFoundError:
        try:
            import fitz  # type: ignore

            doc = fitz.open(str(pdf_path))
        except ModuleNotFoundError as e:
            raise ModuleNotFoundError(
                "PyMuPDF is required to extract and save PDF images. "
                "Install with: python -m pip install pymupdf"
            ) from e

    file_images_dir = images_root / file_prefix
    file_images_dir.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", encoding="utf-8") as out:
        out.write(f"# {pdf_path.stem}\n\n")
        out.write(f"*Source file: {pdf_path.name}*\n\n")

        total_images = 0
        for i in range(len(doc)):
            page_num = i + 1
            page = doc[i]

            out.write(f"## Page {page_num}\n\n")

            text = (page.get_text("text") or "").strip()
            if text:
                out.write(text + "\n\n")
            else:
                out.write("_No text extracted from this page._\n\n")

            # Always render a page screenshot so image output isn't empty even when
            # the PDF contains no extractable embedded bitmap images.
            try:
                page_png_name = f"page_{page_num}.png"
                page_png_path = file_images_dir / page_png_name
                pix = page.get_pixmap(dpi=200)
                pix.save(str(page_png_path))
                rel_path = Path("images") / file_prefix / page_png_name
                out.write(f"![Page {page_num}]({rel_path.as_posix()})\n\n")
            except Exception as e:
                print(
                    f"[warn] Failed to render page image {pdf_path.name} page {page_num}: {e}"
                )

            image_list = page.get_images(full=True)
            if not image_list:
                continue

            total_images += len(image_list)

            image_block = True
            out.write("_Extracted images:_\n\n")

            for img_index, img in enumerate(image_list, start=1):
                xref = img[0]
                base_image = doc.extract_image(xref)
                image_bytes = base_image["image"]
                image_ext = base_image.get("ext") or "png"

                image_name = f"page_{page_num}_img_{img_index}.{image_ext}"
                image_path = file_images_dir / image_name

                with image_path.open("wb") as f:
                    f.write(image_bytes)

                rel_path = Path("images") / file_prefix / image_name
                out.write(f"![Image]({rel_path.as_posix()})\n\n")

        if total_images == 0:
            print(f"[warn] No embedded images found in: {pdf_path}")


def main() -> None:
    args = [a for a in sys.argv[1:] if a != "--force"]
    # Without --force, a file whose Markdown is newer than it is skipped.
    force = "--force" in sys.argv[1:]
    if len(args) != 2:
        print("Usage: python folder_to_md_recursive.py <input_folder> <output_folder> [--force]")
        sys.exit(1)

    input_folder = Path(args[0]).resolve()
    output_folder = Path(args[1]).resolve()

    if not input_folder.is_dir():
        print(f"Input folder does not exist: {input_folder}")
        sys.exit(1)

    output_folder.mkdir(parents=True, exist_ok=True)
    images_root = output_folder / "images"
    images_root.mkdir(parents=True, exist_ok=True)
    tmp_extract_root = output_folder / ".tmp_extract"
    tmp_extract_root.mkdir(parents=True, exist_ok=True)
    epub_filter = write_cleanup_filter(tmp_extract_root)

    # Skip what this script writes. The output folder may be the input folder,
    # so skip it whole only when it is a different folder.
    skipped = [images_root, tmp_extract_root]
    if output_folder != input_folder:
        skipped.append(output_folder)

    files = sorted(
        [
            p
            for p in input_folder.rglob("*")
            if p.is_file() and not any(s in p.parents for s in skipped)
        ]
    )

    if not files:
        print(f"No files found in: {input_folder}")
        sys.exit(0)

    for file_path in files:
        rel = file_path.relative_to(input_folder)
        file_prefix = flat_base_name(rel)
        ext = file_path.suffix.lower()
        output_file = output_folder / f"{file_prefix}.md"
        # Image file names go into Markdown links, so they can't contain spaces.
        image_prefix = link_safe(file_prefix)

        supported = ext in SUPPORTED_PANDOC_EXTENSIONS or ext == SUPPORTED_PDF_EXTENSION
        if (
            supported
            and not force
            and output_file.exists()
            and output_file.stat().st_mtime >= file_path.stat().st_mtime
        ):
            print(f"Already converted, skipping: {file_path.name}")
            continue
        if supported:
            # Start the file's images afresh, so a reconversion leaves no stale
            # or __dup copies behind.
            shutil.rmtree(images_root / image_prefix, ignore_errors=True)

        try:
            if ext in SUPPORTED_PANDOC_EXTENSIONS:
                print(f"Converting with Pandoc: {file_path.name} -> {output_file.name}")
                extract_media_rel = None
                extract_dir = None
                from_format: str | None = None

                if ext == ".xlsm":
                    from_format = "xlsx"
                elif ext == ".csv":
                    from_format = "csv"

                # For PPTX/Docx/Xlsx/EPUB, pandoc can extract embedded images into --extract-media.
                if ext in {".pptx", ".docx", ".xlsx", ".xlsm", ".epub"}:
                    extract_dir = tmp_extract_root / image_prefix
                    extract_dir.mkdir(parents=True, exist_ok=True)
                    extract_media_rel = extract_dir.relative_to(output_folder).as_posix()
                convert_with_pandoc(
                    file_path,
                    output_file,
                    extract_media_rel=extract_media_rel,
                    from_format=from_format,
                    workdir=output_folder,
                    lua_filter=epub_filter if ext == ".epub" else None,
                )
                if extract_media_rel and extract_dir is not None:
                    flatten_extracted_media(
                        extract_dir,
                        output_file,
                        images_root=images_root,
                        extract_base_rel=extract_media_rel,
                        file_prefix=image_prefix,
                    )

            elif ext == SUPPORTED_PDF_EXTENSION:
                print(f"Converting PDF: {file_path.name} -> {output_file.name}")
                pdf_to_markdown(
                    file_path, output_file, images_root, file_prefix=image_prefix
                )

            else:
                print(f"Skipping unsupported file: {file_path.name}")

        except Exception as e:
            print(f"Error converting {file_path.name}: {e}")

    # Avoid leaving temporary extraction subfolders behind.
    shutil.rmtree(tmp_extract_root, ignore_errors=True)

    print("Done.")


if __name__ == "__main__":
    main()
