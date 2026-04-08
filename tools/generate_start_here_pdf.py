from __future__ import annotations

from pathlib import Path
import re
import textwrap


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "START-HERE.md"
OUTPUT = ROOT / "START-HERE.pdf"

PAGE_WIDTH = 595
PAGE_HEIGHT = 842
MARGIN_LEFT = 56
MARGIN_RIGHT = 56
MARGIN_TOP = 64
MARGIN_BOTTOM = 64
FONT_SIZE = 11
LEADING = 15
TITLE_SIZE = 22
HEADING_SIZE = 15
SUBHEADING_SIZE = 12


def escape_pdf_text(value: str) -> str:
    return value.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def wrap_text(text: str, width: int) -> list[str]:
    wrapper = textwrap.TextWrapper(
        width=width,
        break_long_words=False,
        break_on_hyphens=False,
        replace_whitespace=False,
        drop_whitespace=True,
    )
    return wrapper.wrap(text) or [""]


def parse_markdown(path: Path) -> list[tuple[str, str]]:
    blocks: list[tuple[str, str]] = []
    lines = path.read_text(encoding="utf-8").splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip():
            i += 1
            continue
        if line.startswith("# "):
            blocks.append(("title", line[2:].strip()))
            i += 1
            continue
        if line.startswith("## "):
            blocks.append(("heading", line[3:].strip()))
            i += 1
            continue
        if line.startswith("### "):
            blocks.append(("subheading", line[4:].strip()))
            i += 1
            continue
        if line == "---":
            blocks.append(("rule", ""))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            items = []
            while i < len(lines) and re.match(r"^\d+\.\s+", lines[i]):
                items.append(lines[i].strip())
                i += 1
            for item in items:
                blocks.append(("numbered", item))
            continue
        if line.startswith("- "):
            items = []
            while i < len(lines) and lines[i].startswith("- "):
                items.append(lines[i][2:].strip())
                i += 1
            for item in items:
                blocks.append(("bullet", item))
            continue
        paragraph = [line.strip()]
        i += 1
        while i < len(lines):
            candidate = lines[i].rstrip()
            if not candidate.strip():
                i += 1
                break
            if candidate.startswith("# ") or candidate.startswith("## ") or candidate.startswith("- ") or candidate == "---":
                break
            paragraph.append(candidate.strip())
            i += 1
        text = " ".join(paragraph).strip()
        if text:
            blocks.append(("paragraph", text))
    return blocks


class PdfWriter:
    def __init__(self) -> None:
        self.pages: list[str] = []
        self.current_commands: list[str] = []
        self.y = PAGE_HEIGHT - MARGIN_TOP

    def _new_page(self) -> None:
        if self.current_commands:
            self.pages.append("\n".join(self.current_commands) + "\n")
        self.current_commands = []
        self.y = PAGE_HEIGHT - MARGIN_TOP

    def _ensure_space(self, needed: int) -> None:
        if self.y - needed < MARGIN_BOTTOM:
            self._new_page()

    def add_spacer(self, amount: int) -> None:
        self.y -= amount
        if self.y < MARGIN_BOTTOM:
            self._new_page()

    def add_rule(self) -> None:
        self._ensure_space(18)
        y = self.y - 6
        self.current_commands.append(f"0.82 0.86 0.9 RG 1 w {MARGIN_LEFT} {y} m {PAGE_WIDTH - MARGIN_RIGHT} {y} l S")
        self.y -= 16

    def add_line(self, text: str, font: str, size: int, indent: int = 0) -> None:
        self._ensure_space(LEADING)
        tx = MARGIN_LEFT + indent
        escaped = escape_pdf_text(text)
        self.current_commands.append("BT")
        self.current_commands.append(f"/{font} {size} Tf")
        self.current_commands.append(f"1 0 0 1 {tx} {self.y} Tm")
        self.current_commands.append(f"({escaped}) Tj")
        self.current_commands.append("ET")
        self.y -= LEADING

    def finalize(self) -> bytes:
        if self.current_commands:
            self.pages.append("\n".join(self.current_commands) + "\n")

        objects: list[bytes] = []

        def add_object(data: bytes) -> int:
            objects.append(data)
            return len(objects)

        font_regular = add_object(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
        font_bold = add_object(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>")

        page_ids: list[int] = []
        content_ids: list[int] = []

        for page in self.pages:
            stream = page.encode("latin-1", errors="replace")
            content_id = add_object(b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"endstream")
            content_ids.append(content_id)
            page_ids.append(0)

        pages_id = len(objects) + len(self.pages) + 1

        for idx, content_id in enumerate(content_ids):
            page_obj = (
                f"<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 {PAGE_WIDTH} {PAGE_HEIGHT}] "
                f"/Resources << /Font << /F1 {font_regular} 0 R /F2 {font_bold} 0 R >> >> "
                f"/Contents {content_id} 0 R >>"
            ).encode("ascii")
            page_ids[idx] = add_object(page_obj)

        kids = " ".join(f"{page_id} 0 R" for page_id in page_ids).encode("ascii")
        add_object(b"<< /Type /Pages /Kids [" + kids + b"] /Count " + str(len(page_ids)).encode("ascii") + b" >>")
        catalog_id = add_object(f"<< /Type /Catalog /Pages {pages_id} 0 R >>".encode("ascii"))

        pdf = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for i, obj in enumerate(objects, start=1):
            offsets.append(len(pdf))
            pdf.extend(f"{i} 0 obj\n".encode("ascii"))
            pdf.extend(obj)
            pdf.extend(b"\nendobj\n")

        xref_pos = len(pdf)
        pdf.extend(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
        pdf.extend(b"0000000000 65535 f \n")
        for offset in offsets[1:]:
            pdf.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
        pdf.extend(
            f"trailer\n<< /Size {len(objects) + 1} /Root {catalog_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF".encode(
                "ascii"
            )
        )
        return bytes(pdf)


def render_pdf(blocks: list[tuple[str, str]]) -> bytes:
    pdf = PdfWriter()

    for kind, text in blocks:
        if kind == "title":
            for line in wrap_text(text, 34):
                pdf.add_line(line, "F2", TITLE_SIZE)
            pdf.add_spacer(8)
            continue

        if kind == "heading":
            pdf.add_spacer(6)
            for line in wrap_text(text, 48):
                pdf.add_line(line, "F2", HEADING_SIZE)
            pdf.add_spacer(4)
            continue

        if kind == "subheading":
            pdf.add_spacer(4)
            for line in wrap_text(text, 56):
                pdf.add_line(line, "F2", SUBHEADING_SIZE)
            pdf.add_spacer(2)
            continue

        if kind == "rule":
            pdf.add_rule()
            continue

        if kind == "paragraph":
            for line in wrap_text(text, 74):
                pdf.add_line(line, "F1", FONT_SIZE)
            pdf.add_spacer(6)
            continue

        if kind == "bullet":
            wrapped = wrap_text(text, 68)
            first = True
            for line in wrapped:
                prefix = "- " if first else "  "
                pdf.add_line(prefix + line, "F1", FONT_SIZE, indent=10)
                first = False
            pdf.add_spacer(2)
            continue

        if kind == "numbered":
            match = re.match(r"^(\d+\.)\s+(.*)$", text)
            label = match.group(1) if match else "1."
            body = match.group(2) if match else text
            wrapped = wrap_text(body, 66)
            first = True
            for line in wrapped:
                prefix = f"{label} " if first else "   "
                pdf.add_line(prefix + line, "F1", FONT_SIZE, indent=10)
                first = False
            pdf.add_spacer(2)
            continue

    return pdf.finalize()


def main() -> None:
    blocks = parse_markdown(SOURCE)
    OUTPUT.write_bytes(render_pdf(blocks))
    print(f"Created {OUTPUT}")


if __name__ == "__main__":
    main()
