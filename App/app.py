import os, json, re, subprocess, tempfile, shutil
from pathlib import Path
import streamlit as st
from docx import Document


# =========================================================
# CONFIG
# =========================================================

os.environ["PATH"] = "/opt/homebrew/bin:/usr/local/bin:" + os.environ.get("PATH", "")
PANDOC = shutil.which("pandoc")

if not PANDOC:
    st.error("Pandoc not found. Install Pandoc first.")
    st.stop()


# =========================================================
# TYPE MAP (Zotero → CSL)
# =========================================================

TYPE_MAP = {
    "book": "book",
    "bookSection": "chapter",
    "journalArticle": "article-journal",
    "magazineArticle": "article-magazine",
    "newspaperArticle": "article-newspaper",
    "thesis": "thesis",
    "conferencePaper": "paper-conference",
    "report": "report",
    "webpage": "webpage",
    "document": "document",
    "manuscript": "manuscript",
}


# =========================================================
# UTILITIES
# =========================================================

def zotero_date_to_csl(date_str):
    """
    Convert Zotero date strings into CSL 'date-parts' format.

    Supports:
    - YYYY
    - YYYY-MM
    - YYYY-MM-DD
    """
    if not date_str:
        return None

    date_str = str(date_str).strip()

    m = re.search(r"(\d{4})(?:[-/](\d{1,2}))?(?:[-/](\d{1,2}))?", date_str)
    if not m:
        return None

    parts = [int(m.group(1))]
    if m.group(2):
        parts.append(int(m.group(2)))
    if m.group(3):
        parts.append(int(m.group(3)))

    return {"date-parts": [parts]}


def creators_to_csl(creators):
    """
    Convert Zotero creator objects into CSL author/editor format.
    """
    out = []

    for c in creators or []:
        if c.get("lastName"):
            name = {"family": c["lastName"]}
            if c.get("firstName"):
                name["given"] = c["firstName"]
        elif c.get("name"):
            name = {"literal": c["name"]}
        else:
            continue

        role = c.get("creatorType", "author")
        out.append((role, name))

    return out


# =========================================================
# ZOTERO LOADER
# =========================================================

class ZoteroLoader:
    """Loads and cleans BetterBibTeX Zotero JSON exports."""

    @staticmethod
    def load(path: str) -> dict:
        with open(path, "rb") as f:
            return json.load(f)

    @staticmethod
    def items(bbt: dict):
        return bbt.get("items", [])


# =========================================================
# CSL BUILDER
# =========================================================

class CSLBuilder:
    """Converts Zotero items into CSL-JSON for Pandoc."""

    @staticmethod
    def build(bbt: dict) -> list[dict]:
        csl = []

        for it in ZoteroLoader.items(bbt):

            citekey = it.get("citationKey") or it.get("itemKey") or it.get("key")
            if not citekey:
                continue

            rec = {
                "id": citekey,
                "type": TYPE_MAP.get(it.get("itemType", "document"), "document"),
            }

            # --- date ---
            issued = zotero_date_to_csl(it.get("date"))
            if issued:
                rec["issued"] = issued

            # --- title ---
            if it.get("title"):
                rec["title"] = it["title"]

            # --- container title ---
            if it.get("publicationTitle"):
                rec["container-title"] = it["publicationTitle"]
            elif it.get("bookTitle"):
                rec["container-title"] = it["bookTitle"]

            # --- creators ---
            for role, name in creators_to_csl(it.get("creators")):
                if role in ("author", "editor", "translator"):
                    rec.setdefault(role, []).append(name)

            # --- metadata ---
            for k, v in {
                "publisher": "publisher",
                "place": "publisher-place",
                "volume": "volume",
                "issue": "issue",
                "pages": "page",
                "DOI": "DOI",
                "url": "URL",
            }.items():
                if it.get(k):
                    rec[v] = it[k]

            csl.append(rec)

        return csl


# =========================================================
# CITATION MAPPING
# =========================================================

class CitationMapper:
    """Maps Zotero itemKeys → citationKeys for markdown rewriting."""

    @staticmethod
    def build(bbt: dict) -> dict:
        return {
            it["itemKey"].upper(): it["citationKey"]
            for it in ZoteroLoader.items(bbt)
            if it.get("itemKey") and it.get("citationKey")
        }


# =========================================================
# MARKDOWN PROCESSOR
# =========================================================

class MarkdownProcessor:
    """Rewrites custom Zotero citation syntax into Pandoc format."""

    ZQC_RE = re.compile(
        r"""\{\s*\|\s*(?P<auth>[^|]*?)\s*\|\s*
            (?P<loc>[^|]*?)\s*\|\s*
            (?P<extra>[^|]*?)\s*\|\s*
            zu:(?P<libid>\d+):(?P<itemkey>[A-Z0-9]{8})\s*\}""",
        re.I | re.X,
    )

    @classmethod
    def convert(cls, text: str, mapping: dict) -> str:
        def repl(m):
            itemkey = m.group("itemkey").upper()
            citekey = mapping.get(itemkey)

            if not citekey:
                return f"[MISSING_CITEKEY:{itemkey}]"

            loc = m.group("loc").strip()
            extra = m.group("extra").strip()

            suffix = " ".join(x for x in (loc, extra) if x)

            return f"[@{citekey}, {suffix}]" if suffix else f"[@{citekey}]"

        return cls.ZQC_RE.sub(repl, text)


# =========================================================
# PANDOC ENGINE
# =========================================================

class PandocEngine:
    @staticmethod
    def run(md_text: str, csl: list, style_bytes: bytes, filename: str) -> Path:

        base_dir = Path.cwd() / "outputs"
        base_dir.mkdir(exist_ok=True)

        md_path = base_dir / f"{filename}.md"
        bib_path = base_dir / f"{filename}.json"
        style_path = base_dir / "style.csl"
        out_path = base_dir / f"{filename}.docx"

        md_path.write_text(md_text, encoding="utf-8")
        bib_path.write_text(json.dumps(csl, indent=2), encoding="utf-8")
        style_path.write_bytes(style_bytes)

        cmd = [
            PANDOC,
            str(md_path),
            "--citeproc",
            f"--bibliography={bib_path}",
            f"--csl={style_path}",
            "-o",
            str(out_path),
        ]

        result = subprocess.run(cmd, capture_output=True, text=True)

        if result.returncode != 0:
            raise RuntimeError(result.stderr or result.stdout)

        if not out_path.exists():
            raise FileNotFoundError("Pandoc did not generate DOCX")

        return out_path
    
# =========================================================
# DOCX SAVE
# =========================================================

def load_docx_bytes(path: Path) -> bytes:
    with open(path, "rb") as f:
        return f.read()


# =========================================================
# STREAMLIT APP
# =========================================================

st.title("ScrivCompile (Refactored)")

uploaded = st.file_uploader("Upload Markdown", type=["md"])


if uploaded:
    md_text = uploaded.read().decode("utf-8", errors="ignore")
    filename = uploaded.name.replace(".md", "")

    st.session_state["md_text"] = md_text
    st.session_state["filename"] = filename


if st.button("Compile DOCX"):

    bbt = ZoteroLoader.load("zot-books.json")
    style = open("chicago_bibliography.csl", "rb").read()

    csl = CSLBuilder.build(bbt)
    mapping = CitationMapper.build(bbt)

    md2 = MarkdownProcessor.convert(st.session_state["md_text"], mapping)

    try:
        out_path = PandocEngine.run(md2, csl, style, filename)
        docx_bytes = load_docx_bytes(out_path)

        st.success("DOCX generated successfully")
        st.success("Ready!")

        st.caption("Click below to download your document:")
        st.download_button(
            label="Download Word Document",
            data=docx_bytes,
            file_name=f"{filename}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    except Exception as e:
        st.error(str(e))