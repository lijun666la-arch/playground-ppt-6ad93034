#!/usr/bin/env python3
"""Export the actual saved PPTX to PDF and render every page to PNG."""

from __future__ import annotations

from deck_tool import sha256

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


def now() -> str:
    return datetime.now(timezone.utc).isoformat()


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def run_command(argv: list[str], timeout: int = 240, env: dict[str, str] | None = None) -> dict[str, Any]:
    started = now()
    completed = subprocess.run(argv, capture_output=True, text=True, timeout=timeout, env=env, check=False)
    result = {
        "argv": argv,
        "started_at": started,
        "finished_at": now(),
        "exit_code": completed.returncode,
        "stdout": completed.stdout[-12000:],
        "stderr": completed.stderr[-12000:],
    }
    if completed.returncode != 0:
        raise RuntimeError("Renderer command failed: " + json.dumps(result, ensure_ascii=False))
    return result


def pdf_page_count(pdf: Path, commands: list[dict[str, Any]]) -> int:
    pdfinfo = shutil.which("pdfinfo")
    if pdfinfo:
        result = run_command([pdfinfo, str(pdf)], timeout=60)
        commands.append(result)
        match = re.search(r"^Pages:\s+(\d+)\s*$", result["stdout"], re.MULTILINE)
        if not match:
            raise RuntimeError("pdfinfo did not report a page count")
        return int(match.group(1))
    # Fallback for minimal environments; reliable enough only for simple exported PDFs.
    data = pdf.read_bytes()
    count = len(re.findall(rb"/Type\s*/Page(?!s)\b", data))
    if count < 1:
        raise RuntimeError("pdfinfo is unavailable and the PDF page count could not be established")
    return count


def as_applescript_string(path: Path) -> str:
    return '"' + str(path).replace("\\", "\\\\").replace('"', '\\"') + '"'


def export_powerpoint(deck: Path, pdf: Path, work: Path) -> dict[str, Any]:
    osascript = shutil.which("osascript")
    if not osascript:
        raise RuntimeError("PowerPoint rendering requires macOS osascript")
    script_path = work / "export_powerpoint.applescript"
    script = f"""tell application "Microsoft PowerPoint"
    activate
    open POSIX file {as_applescript_string(deck)}
    delay 2
    set deckPresentation to active presentation
    save deckPresentation in POSIX file {as_applescript_string(pdf)} as save as PDF
    close deckPresentation saving no
end tell
"""
    script_path.write_text(script, encoding="utf-8")
    return run_command([osascript, str(script_path)], timeout=240)


def export_keynote(deck: Path, pdf: Path, work: Path) -> dict[str, Any]:
    osascript = shutil.which("osascript")
    if not osascript:
        raise RuntimeError("Keynote rendering requires macOS osascript")
    script_path = work / "export_keynote.applescript"
    script = f"""with timeout of 240 seconds
    tell application "Keynote"
        launch
        delay 2
        set deckFile to POSIX file {as_applescript_string(deck)} as alias
        open deckFile
        delay 3
        set deckDocument to front document
        export deckDocument to POSIX file {as_applescript_string(pdf)} as PDF
        close deckDocument saving no
    end tell
end timeout
"""
    script_path.write_text(script, encoding="utf-8")
    return run_command([osascript, str(script_path)], timeout=240)


def export_libreoffice(deck: Path, pdf: Path, work: Path, executable: str) -> dict[str, Any]:
    export_dir = work / "libreoffice-export"
    profile = work / "libreoffice-profile"
    export_dir.mkdir(parents=True, exist_ok=True)
    profile.mkdir(parents=True, exist_ok=True)
    env = os.environ.copy()
    argv = [
        executable,
        "--headless",
        "--nologo",
        "--nolockcheck",
        "--nodefault",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile.resolve().as_uri()}",
        "--convert-to",
        "pdf",
        "--outdir",
        str(export_dir),
        str(deck),
    ]
    result = run_command(argv, timeout=240, env=env)
    produced = export_dir / (deck.stem + ".pdf")
    if not produced.is_file():
        raise RuntimeError(f"LibreOffice returned success but did not create {produced}")
    shutil.copy2(produced, pdf)
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--deck", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--work", type=Path, required=True)
    parser.add_argument("--record", type=Path, required=True)
    parser.add_argument("--renderer", choices=("auto", "libreoffice", "powerpoint", "keynote"), default="auto")
    parser.add_argument("--dpi", type=int, default=120)
    args = parser.parse_args()

    deck = args.deck.resolve()
    output_dir = args.output_dir.resolve()
    work = args.work.resolve()
    record_path = args.record.resolve()
    work.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    temporary_pdf = work / (deck.stem + ".pdf")
    final_pdf = output_dir / (deck.stem + ".pdf")
    record: dict[str, Any] = {
        "schema": "source-bound-slides/export-record-v1",
        "started_at": now(),
        "deck": str(deck),
        "requested_renderer": args.renderer,
        "status": "running",
        "commands": [],
    }
    write_json(record_path, record)

    try:
        deck_digest = sha256(deck)
        if not deck.is_file():
            raise FileNotFoundError(f"PPTX does not exist: {deck}")
        renderer = args.renderer
        executable = None
        if renderer in ("auto", "libreoffice"):
            executable = shutil.which("soffice") or shutil.which("libreoffice")
            if executable:
                renderer = "libreoffice"
                record["commands"].append(export_libreoffice(deck, temporary_pdf, work, executable))
            elif renderer == "libreoffice":
                raise RuntimeError("No soffice/libreoffice executable was found")
        if renderer == "powerpoint" or (renderer == "auto" and not temporary_pdf.is_file()):
            if sys.platform == "darwin" and Path("/Applications/Microsoft PowerPoint.app").is_dir():
                renderer = "powerpoint"
                record["commands"].append(export_powerpoint(deck, temporary_pdf, work))
            elif renderer == "powerpoint":
                raise RuntimeError("Microsoft PowerPoint.app is unavailable on this host")
        if renderer == "keynote":
            if sys.platform == "darwin" and Path("/Applications/Keynote.app").is_dir():
                record["commands"].append(export_keynote(deck, temporary_pdf, work))
            else:
                raise RuntimeError("Keynote.app is unavailable on this host")
        if not temporary_pdf.is_file():
            raise RuntimeError("No supported Office renderer was found; install/use the environment's office-renderer and rerun explicitly")
        if temporary_pdf.stat().st_size < 100:
            raise RuntimeError("Exported PDF is unexpectedly small")

        pages = pdf_page_count(temporary_pdf, record["commands"])
        pdftoppm = shutil.which("pdftoppm")
        if not pdftoppm:
            raise RuntimeError("pdftoppm is required to create page previews")
        preview_work = work / "preview-pages"
        preview_work.mkdir(parents=True, exist_ok=True)
        for stale in preview_work.glob("page-*.png"):
            stale.unlink()
        prefix = preview_work / "page"
        record["commands"].append(run_command([pdftoppm, "-png", "-r", str(args.dpi), str(temporary_pdf), str(prefix)], timeout=240))
        produced_previews = sorted(preview_work.glob("page-*.png"), key=lambda path: int(re.search(r"(\d+)$", path.stem).group(1)))
        if len(produced_previews) != pages:
            raise RuntimeError(f"PDF has {pages} pages but {len(produced_previews)} PNG previews were generated")
        if any(path.stat().st_size < 100 for path in produced_previews):
            raise RuntimeError("At least one rendered PNG is unexpectedly small")

        # Replace final artifacts only after the complete render succeeded.
        shutil.copy2(temporary_pdf, final_pdf)
        previews_dir = output_dir / "previews"
        previews_dir.mkdir(parents=True, exist_ok=True)
        for stale in previews_dir.glob("slide-*.png"):
            stale.unlink()
        final_previews = []
        for index, source in enumerate(produced_previews, 1):
            destination = previews_dir / f"slide-{index:03d}.png"
            shutil.copy2(source, destination)
            final_previews.append(str(destination.relative_to(output_dir)))

        if sha256(deck) != deck_digest:
            raise RuntimeError("The input PPTX changed during export")
        record.update(
            {
                "status": "success",
                "deck_sha256": deck_digest,
                "pdf_sha256": sha256(final_pdf),
                "finished_at": now(),
                "renderer": renderer,
                "pdf": str(final_pdf),
                "pdf_bytes": final_pdf.stat().st_size,
                "page_count": pages,
                "previews": final_previews,
                "error": None,
            }
        )
        write_json(record_path, record)
        print(json.dumps({"status": "success", "pdf": str(final_pdf), "pages": pages, "previews": len(final_previews)}, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        record.update({"status": "failed", "finished_at": now(), "error": f"{type(exc).__name__}: {exc}"})
        write_json(record_path, record)
        print(json.dumps({"status": "failed", "error": record["error"], "record": str(record_path)}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
