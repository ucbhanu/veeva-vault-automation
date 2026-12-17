"""Download matching Veeva source versions, annotations, and audit trails, and create an input manifest."""
from __future__ import annotations

import argparse
import csv
import io
import math
import mimetypes
import os
import re
import ssl
import sys
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import requests
from fpdf import FPDF
from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.errors import PyPdfError
from pypdf.generic import ArrayObject, DecodedStreamObject, DictionaryObject, FloatObject, NameObject, RectangleObject
from requests.adapters import HTTPAdapter

FILENAME_PATTERN = re.compile(r'filename="?([^";]+)"?')
FONT_FOLDER = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
AUDIT_COLUMNS = [("timestamp", "Timestamp (UTC)", 34), ("full_name", "User", 36), ("action", "Action", 32), ("event_description", "Description", 55), ("field_name", "Field", 30), ("old_value", "Old value", 45), ("new_value", "New value", 45)]
MANIFEST_FIELDS = ["document_number", "document_name", "filename__v", "version", "document_id", "status", "downloaded_file", "error", "annotation_status", "annotation_file", "audit_status", "audit_file"]


def windows_trust_context() -> ssl.SSLContext:
    context = ssl.create_default_context()
    for store_name in ("ROOT", "CA"):
        for certificate, encoding, _trust in ssl.enum_certificates(store_name):
            if encoding == "x509_asn":
                context.load_verify_locations(cadata=ssl.DER_cert_to_PEM_cert(certificate))
    return context


class WindowsTrustAdapter(HTTPAdapter):
    def __init__(self, *args: Any, **kwargs: Any) -> None:
        self.ssl_context = windows_trust_context()
        super().__init__(*args, **kwargs)

    def init_poolmanager(self, connections: int, maxsize: int, block: bool = False, **pool_kwargs: Any) -> None:
        pool_kwargs["ssl_context"] = self.ssl_context
        super().init_poolmanager(connections, maxsize, block=block, **pool_kwargs)

    def proxy_manager_for(self, proxy: str, **proxy_kwargs: Any) -> Any:
        proxy_kwargs["ssl_context"] = self.ssl_context
        return super().proxy_manager_for(proxy, **proxy_kwargs)


HTTP = requests.Session()
HTTP.mount("https://", WindowsTrustAdapter())


def load_env_file(path: Path) -> None:
    if not path.is_file():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        name, value = line.split("=", 1)
        os.environ[name.strip()] = value.strip().strip('"').strip("'")


def required_config(name: str) -> str:
    value = os.environ.get(name, "").strip()
    if not value:
        raise ValueError(f"Set a value for {name} in .env")
    return value


def configure_proxy() -> None:
    proxy = os.environ.get("VEEVA_PROXY", "").strip()
    if proxy:
        HTTP.proxies.update({"http": proxy, "https": proxy})
        print(f"Using proxy from VEEVA_PROXY: {urlparse(proxy).hostname}:{urlparse(proxy).port}")
    else:
        print("VEEVA_PROXY not set; connecting without an explicit proxy")


def authenticate(auth_url: str, username: str, password: str) -> tuple[str, str]:
    response = HTTP.post(auth_url, data={"username": username, "password": password}, headers={"Accept": "application/json"}, timeout=30)
    response.raise_for_status()
    payload = response.json()
    if payload.get("responseStatus") != "SUCCESS":
        raise RuntimeError(f"Authentication failed: {payload}")
    session_id = payload["sessionId"]
    vaults = payload.get("vaultIds", [])
    available = ", ".join(f"{item.get('id')} ({urlparse(str(item.get('url', ''))).hostname})" for item in vaults)
    wanted_id = os.environ.get("VEEVA_VAULT_ID", "").strip()
    if wanted_id:
        vault = next((item for item in vaults if str(item.get("id")) == wanted_id), None)
        if vault is None:
            raise RuntimeError(f"VEEVA_VAULT_ID={wanted_id} is not available to this user; available: {available}")
    else:
        vault_id = str(payload.get("vaultId", ""))
        vault = next((item for item in vaults if str(item.get("id")) == vault_id), None)
        if vault is None and len(vaults) == 1:
            vault = vaults[0]
    if not vault or not vault.get("url"):
        raise RuntimeError("Authentication succeeded without a Vault API URL")
    vault_id = str(vault.get("id"))
    api_root = vault["url"].rstrip("/")
    if not api_root.endswith("/api"):
        api_root += "/api"
    auth_host, api_host = urlparse(auth_url).hostname, urlparse(api_root).hostname
    # Vault falls back to the user's default Vault when the requested one is not accessible.
    if not wanted_id and api_host != auth_host:
        raise RuntimeError(f"Signed in at {auth_host} but Vault returned {api_host}; this user has no access to {auth_host}. Available: {available}. Set VEEVA_VAULT_ID to use a listed Vault deliberately.")
    print(f"Authenticated. vaultId={vault_id}; API host={api_host}")
    return session_id, api_root


def api_request(response: requests.Response, context: str) -> dict[str, Any]:
    response.raise_for_status()
    payload = response.json()
    if payload.get("responseStatus") not in {"SUCCESS", "WARNING"}:
        raise RuntimeError(f"{context} failed: {payload.get('errors', payload)}")
    return payload


def fetch_all_pages(first: dict[str, Any], api_root: str, headers: dict[str, str], context: str) -> list[dict[str, Any]]:
    records = list(first.get("data", []))
    next_page = first.get("responseDetails", {}).get("next_page")
    host_root = api_root[:-4] if api_root.endswith("/api") else api_root
    while next_page:
        page = api_request(HTTP.get(f"{host_root}{next_page}", headers=headers, timeout=120), context)
        records.extend(page.get("data", []))
        next_page = page.get("responseDetails", {}).get("next_page")
    return records


def write_file(destination: Path, content: bytes) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    partial = destination.with_name(destination.name + ".part")
    try:
        partial.write_bytes(content)
        partial.replace(destination)
    except OSError:
        partial.unlink(missing_ok=True)
        raise


def get_metadata(api_root: str, api_version: str, session_id: str, object_name: str = "product__v") -> dict[str, Any]:
    response = HTTP.get(f"{api_root}/{api_version}/metadata/vobjects/{object_name}", headers={"Authorization": session_id, "Accept": "application/json"}, timeout=30)
    payload = api_request(response, "Metadata request")
    print(f"Metadata OK for object: {object_name}")
    return payload


def query_documents(api_root: str, api_version: str, session_id: str, name_contains: str) -> list[dict[str, Any]]:
    escaped_name = name_contains.replace("'", "\\'")
    query = "SELECT id, name__v, filename__v, document_number__v, major_version_number__v, minor_version_number__v " + f"FROM allversions documents WHERE name__v CONTAINS ('{escaped_name}')"
    headers = {"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json", "Authorization": session_id}
    first = api_request(HTTP.post(f"{api_root}/{api_version}/query", data={"q": query}, headers=headers, timeout=30), "Document query")
    records = fetch_all_pages(first, api_root, headers, "Document query page")
    print(f"Query matched {len(records)} document version(s).")
    for row in records[:10]:
        filename = row.get("filename__v") or "(not set)"
        printable = filename.encode("ascii", errors="backslashreplace").decode("ascii")
        print(f"filename__v: {printable}")
    if len(records) > 10:
        print(f"... {len(records) - 10} more filename__v values are in the manifest")
    return records


def download_document_version(api_root: str, api_version: str, session_id: str, document: dict[str, Any], input_folder: Path, verbose: bool = True) -> Path:
    major = document.get("major_version_number__v")
    minor = document.get("minor_version_number__v")
    if major is None or minor is None:
        raise ValueError(f"Missing major/minor version fields for document {document.get('id')}")
    version = f"{major}.{minor}"
    url = f"{api_root}/{api_version}/objects/documents/{document['id']}/versions/{major}/{minor}/file"
    response = HTTP.get(url, headers={"Authorization": session_id}, timeout=120)
    response.raise_for_status()
    if "application/json" in response.headers.get("Content-Type", ""):
        payload = response.json()
        raise RuntimeError(f"Download failed for {document['id']} v{version}: {payload.get('errors', payload)}")
    match = FILENAME_PATTERN.search(response.headers.get("Content-Disposition", ""))
    original_name = Path(match.group(1).strip()).name if match else Path(str(document.get("filename__v") or "")).name
    if not original_name:
        content_type = response.headers.get("Content-Type", "")
        extension = mimetypes.guess_extension(content_type.split(";")[0].strip()) or ".bin"
        original_name = f"{document.get('name__v', document['id'])}{extension}"
    doc_number = str(document.get("document_number__v", document["id"]))
    prefix = f"{doc_number}_v{version}_"
    filename = original_name if original_name.casefold().startswith(prefix.casefold()) else prefix + original_name
    destination = input_folder / doc_number / "Source" / filename
    write_file(destination, response.content)
    printable = str(document.get("filename__v") or "(not set)").encode("ascii", errors="backslashreplace").decode("ascii")
    if verbose:
        print(f"Downloaded {doc_number} v{version}: filename__v={printable}")
    return destination


def annotation_path(input_folder: Path, document: dict[str, Any]) -> Path:
    number = str(document.get("document_number__v", document["id"]))
    version = f"{document['major_version_number__v']}.{document['minor_version_number__v']}"
    return input_folder / number / "Annotations" / f"{number}_v{version}_Annotation.pdf"


def audit_trail_path(input_folder: Path, document: dict[str, Any]) -> Path:
    number = str(document.get("document_number__v", document["id"]))
    version = f"{document['major_version_number__v']}.{document['minor_version_number__v']}"
    return input_folder / number / "Audit_Trail" / f"{number}_v{version}_audit_trail.pdf"


def download_annotations(api_root: str, api_version: str, session_id: str, document: dict[str, Any], input_folder: Path) -> Path:
    major = document.get("major_version_number__v")
    minor = document.get("minor_version_number__v")
    url = f"{api_root}/{api_version}/objects/documents/{document['id']}/versions/{major}/{minor}/annotations/file"
    response = HTTP.get(url, headers={"Authorization": session_id}, timeout=120)
    response.raise_for_status()
    if "application/json" in response.headers.get("Content-Type", ""):
        payload = response.json()
        raise RuntimeError(f"Annotation export failed for {document['id']} v{major}.{minor}: {payload.get('errors', payload)}")
    title = f"{document.get('document_number__v', document['id'])} v{major}.{minor}"
    try:
        titles = fetch_annotation_titles(api_root, api_version, session_id, document)
    except (requests.RequestException, RuntimeError, ValueError) as error:
        print(f"\nWarning: annotation titles unavailable for {title}: {error}")
        titles = {}
    try:
        content = make_annotations_visible(response.content, title, titles)
    except (PyPdfError, ValueError, KeyError, TypeError) as error:
        print(f"\nWarning: kept Vault annotation export unchanged for {title}: {error}")
        content = response.content
    destination = annotation_path(input_folder, document)
    write_file(destination, content)
    return destination


def pdf_color(values: Any, stroke: bool, default: tuple[float, ...]) -> str:
    components = [float(value) for value in (values or default)]
    operator = {1: "g", 3: "rg", 4: "k"}.get(len(components))
    if operator is None:
        components, operator = list(default), "rg"
    return " ".join(f"{value:.4f}" for value in components) + " " + (operator.upper() if stroke else operator)


def arrow_head(tip: tuple[float, float], tail: tuple[float, float], size: float) -> str:
    dx, dy = tip[0] - tail[0], tip[1] - tail[1]
    length = math.hypot(dx, dy) or 1.0
    ux, uy = dx / length, dy / length
    left = (tip[0] - size * ux - size / 2 * uy, tip[1] - size * uy + size / 2 * ux)
    right = (tip[0] - size * ux + size / 2 * uy, tip[1] - size * uy - size / 2 * ux)
    return f"{left[0]:.2f} {left[1]:.2f} m {tip[0]:.2f} {tip[1]:.2f} l {right[0]:.2f} {right[1]:.2f} l S"


def appearance_commands(annot: DictionaryObject) -> tuple[str, list[float]] | None:
    kind = annot.get("/Subtype")
    rect = [float(value) for value in annot["/Rect"]]
    if kind in ("/Highlight", "/Underline", "/StrikeOut", "/Squiggly"):
        points = [float(value) for value in annot["/QuadPoints"]] if "/QuadPoints" in annot else [rect[0], rect[3], rect[2], rect[3], rect[0], rect[1], rect[2], rect[1]]
        commands = []
        for start in range(0, len(points) - 7, 8):
            x1, y1, x2, y2, x3, y3, x4, y4 = points[start:start + 8]
            bottom, top = (y3 + y4) / 2, (y1 + y2) / 2
            y = (bottom + top) / 2 if kind == "/StrikeOut" else bottom + 0.5
            commands.append(f"1 w {x3:.2f} {y:.2f} m {x4:.2f} {y:.2f} l S")
        # Vault's viewer marks selected text with a red underline; a filled highlight would cover the content.
        color = "0.85 0.1 0.1 RG" if kind == "/Highlight" else pdf_color(annot["/C"] if "/C" in annot else None, True, (1, 0, 0))
        return "\n".join([color, *commands]), points + rect
    if kind == "/Line" and "/L" in annot:
        x1, y1, x2, y2 = [float(value) for value in annot["/L"]]
        border = annot["/BS"] if "/BS" in annot else {}
        width = float(border.get("/W", 1))
        commands = [pdf_color(annot["/C"] if "/C" in annot else None, True, (0, 0, 0)), f"{width:.2f} w", f"{x1:.2f} {y1:.2f} m {x2:.2f} {y2:.2f} l S"]
        ends = [str(value) for value in annot["/LE"]] if "/LE" in annot else []
        size = max(6.0, width * 4)
        if len(ends) == 2 and ends[0] in ("/OpenArrow", "/ClosedArrow"):
            commands.append(arrow_head((x1, y1), (x2, y2), size))
        if len(ends) == 2 and ends[1] in ("/OpenArrow", "/ClosedArrow"):
            commands.append(arrow_head((x2, y2), (x1, y1), size))
        return "\n".join(commands), [x1 - size, y1 - size, x1 + size, y1 + size, x2 - size, y2 - size, x2 + size, y2 + size] + rect
    return None


def add_appearance(writer: PdfWriter, annot: DictionaryObject) -> None:
    drawing = appearance_commands(annot)
    if drawing is None:
        return
    commands, points = drawing
    xs, ys = points[0::2], points[1::2]
    # BBox must equal Rect, otherwise viewers scale the drawing into Rect.
    bbox = ArrayObject(FloatObject(round(value, 2)) for value in (min(xs), min(ys), max(xs), max(ys)))
    opacity = FloatObject(float(annot["/CA"]) if "/CA" in annot else 1.0)
    state = DictionaryObject({NameObject("/Type"): NameObject("/ExtGState"), NameObject("/CA"): opacity, NameObject("/ca"): opacity})
    stream = DecodedStreamObject()
    stream.set_data(("/GS0 gs\n" + commands).encode("latin-1"))
    stream.update({NameObject("/Type"): NameObject("/XObject"), NameObject("/Subtype"): NameObject("/Form"), NameObject("/BBox"): bbox, NameObject("/Resources"): DictionaryObject({NameObject("/ExtGState"): DictionaryObject({NameObject("/GS0"): state})})})
    annot[NameObject("/Rect")] = bbox
    annot[NameObject("/AP")] = DictionaryObject({NameObject("/N"): writer._add_object(stream)})


def pdf_date(value: Any) -> str:
    match = re.match(r"D:(\d{4})(\d{2})(\d{2})(\d{2})?(\d{2})?", str(value or ""))
    if not match:
        return str(value or "")
    year, month, day, hour, minute = match.groups()
    return f"{year}-{month}-{day} {hour or '00'}:{minute or '00'}"


MARGIN_WIDTH = 210.0
LINE_HEIGHT = 10.0


def add_fonts(pdf: FPDF) -> str:
    if all((FONT_FOLDER / name).is_file() for name in ("arial.ttf", "arialbd.ttf", "ariali.ttf")):
        pdf.add_font("Arial", "", str(FONT_FOLDER / "arial.ttf"))
        pdf.add_font("Arial", "B", str(FONT_FOLDER / "arialbd.ttf"))
        pdf.add_font("Arial", "I", str(FONT_FOLDER / "ariali.ttf"))
        return "Arial"
    return "Helvetica"


def normalized(text: Any) -> str:
    return " ".join(str(text or "").split())


def fetch_annotation_titles(api_root: str, api_version: str, session_id: str, document: dict[str, Any]) -> dict[tuple[int, str], list[str]]:
    """Vault keeps the selected text / note title only in its annotation JSON, not in the exported PDF."""
    major, minor = document["major_version_number__v"], document["minor_version_number__v"]
    headers = {"Authorization": session_id, "Accept": "application/json"}
    url = f"{api_root}/{api_version}/objects/documents/{document['id']}/versions/{major}/{minor}/annotations"
    first = api_request(HTTP.get(url, params={"limit": 500}, headers=headers, timeout=120), "Annotation read")
    titles: dict[tuple[int, str], list[str]] = {}
    for item in fetch_all_pages(first, api_root, headers, "Annotation read page"):
        title = str(item.get("title__sys") or "").strip()
        page = (item.get("placemark") or {}).get("page_number__sys")
        if title and page:
            titles.setdefault((int(page), normalized(item.get("comment__sys"))), []).append(title)
    return titles


def annotation_summary_pdf(rows: list[list[str]], title: str) -> bytes:
    pdf, family = report_pdf(f"Annotation Summary - {title}", f"{len(rows)} annotation(s) on rotated pages; comment text as exported from Vault")
    with pdf.table(col_widths=[10, 12, 50, 36, 169], text_align="LEFT", repeat_headings=1) as table:
        heading = table.row()
        for label in ("#", "Page", "Title", "Author", "Comment"):
            heading.cell(label)
        for values in rows:
            row = table.row()
            for value in values:
                row.cell(value)
    return bytes(pdf.output())


def draw_comment_column(pdf: FPDF, family: str, left: float, notes: list[dict[str, Any]]) -> float:
    """Vault viewer layout: 'n. Title' (bold, underlined), comment, [author]; replies indented. Returns the bottom y."""

    def safe(text: str) -> str:
        return text if family == "Arial" else text.encode("latin-1", "replace").decode("latin-1")

    def comment_with_author(entry: dict[str, Any], indent: float) -> None:
        pdf.set_left_margin(left + indent)
        pdf.set_x(left + indent)
        if entry["comment"]:
            pdf.set_font(family, "", 8)
            pdf.set_text_color(40, 40, 40)
            pdf.write(LINE_HEIGHT, safe(entry["comment"]) + "   ")
        pdf.set_font(family, "I", 8)
        pdf.set_text_color(130, 130, 130)
        pdf.write(LINE_HEIGHT, safe(f"[{entry['author']}]"))
        pdf.ln(LINE_HEIGHT)

    cursor = 12.0
    for note in notes:
        cursor = max(cursor, note["y"] - 4)
        pdf.set_left_margin(left)
        pdf.set_xy(left, cursor)
        pdf.set_font(family, "", 8)
        pdf.set_text_color(40, 40, 40)
        pdf.write(LINE_HEIGHT, f"{note['number']}. ")
        if note["title"]:
            pdf.set_font(family, "BU", 8)
            pdf.write(LINE_HEIGHT, safe(note["title"]))
            pdf.ln(LINE_HEIGHT)
            comment_with_author(note, 0)
        else:
            comment_with_author(note, pdf.get_x() - left)
        for reply in note["replies"]:
            pdf.set_y(pdf.get_y() + 2)
            comment_with_author(reply, 14)
        cursor = pdf.get_y() + 8
    pdf.set_left_margin(0)
    return cursor


def comment_margin_pdf(width: float, height: float, notes: list[dict[str, Any]]) -> tuple[bytes, float]:
    """Overlay with numbered markers on the page and the comment column on the right; grows taller if comments need room."""
    left = width + 10
    scratch = FPDF(unit="pt", format=(width + MARGIN_WIDTH, 100000))
    family = add_fonts(scratch)
    scratch.set_auto_page_break(False)
    scratch.set_margins(0, 0, 10)
    scratch.add_page()
    total = max(height, draw_comment_column(scratch, family, left, notes) + 4)

    pdf = FPDF(unit="pt", format=(width + MARGIN_WIDTH, total))
    add_fonts(pdf)
    pdf.set_auto_page_break(False)
    pdf.set_margins(0, 0, 10)
    pdf.add_page()
    pdf.set_fill_color(255, 255, 255)
    # Cover page content that bleeds past the crop box, and the added space below the page.
    pdf.rect(width, 0, MARGIN_WIDTH, total, "F")
    if total > height:
        pdf.rect(0, height, width, total - height, "F")
    pdf.set_draw_color(200, 200, 200)
    pdf.line(width, 0, width, total)
    pdf.set_font(family, "B", 7)
    pdf.set_text_color(220, 0, 0)
    for note in notes:
        pdf.text(min(max(note["x"] + 1, 2), width - 8), min(max(note["y"] - 1, 8), height - 2), str(note["number"]))
    draw_comment_column(pdf, family, left, notes)
    return bytes(pdf.output()), total - height


def add_comment_margin(page: Any, notes: list[dict[str, Any]]) -> None:
    box = page.cropbox
    left, bottom, right, top = float(box.left), float(box.bottom), float(box.right), float(box.top)
    placed = [{**note, "x": note["right"] - left, "y": top - note["top"]} for note in notes]
    overlay_bytes, extra = comment_margin_pdf(right - left, top - bottom, placed)
    overlay = PdfReader(io.BytesIO(overlay_bytes)).pages[0]
    page.merge_transformed_page(overlay, Transformation().translate(left, bottom - extra))
    media = page.mediabox
    page.mediabox = RectangleObject([min(float(media.left), left), min(float(media.bottom), bottom - extra), max(float(media.right), right + MARGIN_WIDTH), max(float(media.top), top)])
    page.cropbox = RectangleObject([left, bottom - extra, right + MARGIN_WIDTH, top])


def make_annotations_visible(content: bytes, title: str, titles: dict[tuple[int, str], list[str]] | None = None) -> bytes:
    """Vault exports highlights/lines without appearances and shows comments only in its viewer; draw both into the PDF."""
    titles = {key: list(values) for key, values in (titles or {}).items()}
    writer = PdfWriter(clone_from=PdfReader(io.BytesIO(content)))
    rotated_rows = []
    changed = False
    number = 0
    for page_number, page in enumerate(writer.pages, start=1):
        entries: dict[Any, dict[str, Any]] = {}
        for reference in page["/Annots"] if "/Annots" in page else []:
            annot = reference.get_object()
            if annot.get("/Subtype") == "/Link":
                continue
            if "/AP" not in annot:
                add_appearance(writer, annot)
            rect = [float(value) for value in annot["/Rect"]]
            parent = annot.raw_get("/IRT") if "/IRT" in annot else None
            entries[getattr(reference, "idnum", id(annot))] = {
                "author": str(annot["/T"]) if "/T" in annot else "",
                "comment": (str(annot["/Contents"]) if "/Contents" in annot else "").replace("\r", "\n").strip(),
                "right": max(rect[0], rect[2]),
                "top": max(rect[1], rect[3]),
                "parent": getattr(parent, "idnum", None),
                "replies": [],
                "title": "",
            }
        notes = []
        for entry in entries.values():
            if entry["parent"] in entries:
                entries[entry["parent"]]["replies"].append(entry)
            else:
                notes.append(entry)
        notes.sort(key=lambda entry: -entry["top"])
        for note in notes:
            number += 1
            note["number"] = number
            candidates = titles.get((page_number, normalized(note["comment"])))
            note["title"] = candidates.pop(0) if candidates else ""
        if not notes:
            continue
        changed = True
        if page.rotation:
            for note in notes:
                for entry in [note, *note["replies"]]:
                    rotated_rows.append([str(note["number"]), str(page_number), note["title"], entry["author"], entry["comment"]])
        else:
            add_comment_margin(page, notes)
    if not changed:
        return content
    if rotated_rows:
        writer.append(PdfReader(io.BytesIO(annotation_summary_pdf(rotated_rows, title))))
    output = io.BytesIO()
    writer.write(output)
    return output.getvalue()


def fetch_audit_entries(api_root: str, api_version: str, session_id: str, document_id: str, cache: dict[str, Any]) -> list[dict[str, Any]]:
    if document_id not in cache:
        headers = {"Authorization": session_id, "Accept": "application/json"}
        url = f"{api_root}/{api_version}/objects/documents/{document_id}/audittrail"
        try:
            first = api_request(HTTP.get(url, params={"limit": 1000}, headers=headers, timeout=120), "Audit trail request")
            cache[document_id] = fetch_all_pages(first, api_root, headers, "Audit trail page")
        except (requests.RequestException, RuntimeError, ValueError) as error:
            cache[document_id] = error
    if isinstance(cache[document_id], Exception):
        raise RuntimeError(str(cache[document_id]))
    return cache[document_id]


def report_pdf(heading: str, subheading: str) -> tuple[FPDF, str]:
    pdf = FPDF(orientation="L", format="A4")
    family = add_fonts(pdf)
    pdf.set_auto_page_break(auto=True, margin=10)
    pdf.add_page()
    pdf.set_font(family, "B", 13)
    pdf.cell(text=heading, new_x="LMARGIN", new_y="NEXT")
    pdf.set_font(family, "", 9)
    pdf.cell(text=subheading, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(2)
    pdf.set_font(family, "", 7)
    return pdf, family


def audit_trail_pdf(entries: list[dict[str, Any]], number: str, version: str, document_id: str) -> bytes:
    pdf, _family = report_pdf(f"Audit Trail - {number} v{version}", f"Vault document ID {document_id}; {len(entries)} event(s)")
    with pdf.table(col_widths=[width for _, _, width in AUDIT_COLUMNS], text_align="LEFT", repeat_headings=1) as table:
        heading = table.row()
        for _, label, _ in AUDIT_COLUMNS:
            heading.cell(label)
        for entry in entries:
            row = table.row()
            for key, _, _ in AUDIT_COLUMNS:
                value = entry.get(key) or (entry.get("user_name") if key == "full_name" else "")
                row.cell(str(value or ""))
    return bytes(pdf.output())


def download_audit_trail(api_root: str, api_version: str, session_id: str, document: dict[str, Any], input_folder: Path, cache: dict[str, Any]) -> Path:
    """Write the version's audit events as PDF; the document history is fetched once per document via cache."""
    document_id = str(document["id"])
    version = f"{document['major_version_number__v']}.{document['minor_version_number__v']}"
    entries = [entry for entry in fetch_audit_entries(api_root, api_version, session_id, document_id, cache) if str(entry.get("version", "")) == version]
    entries.sort(key=lambda entry: str(entry.get("timestamp", "")))
    destination = audit_trail_path(input_folder, document)
    write_file(destination, audit_trail_pdf(entries, str(document.get("document_number__v", document_id)), version, document_id))
    return destination


def connect() -> tuple[str, str, str]:
    load_env_file(Path(__file__).with_name(".env"))
    configure_proxy()
    api_version = os.environ.get("VEEVA_API_VERSION", "v26.2").strip()
    session_id, api_root = authenticate(required_config("AUTH_URL"), required_config("VEEVA_USERNAME"), required_config("VEEVA_PASSWORD"))
    return api_root, api_version, session_id


def find_document_versions(api_root: str, api_version: str, session_id: str, reference: str, version: str = "all") -> list[dict[str, Any]]:
    """reference = document number (e.g. PP-DRS-ACT-US-0053) or numeric document ID; version = '0.1', 'latest' or 'all'."""
    reference = reference.strip()
    if reference.isdigit():
        condition = f"id = {reference}"
    elif re.fullmatch(r"[A-Za-z0-9_.\-]+", reference):
        condition = f"document_number__v = '{reference}'"
    else:
        raise ValueError(f"Not a document number or ID: {reference!r}")
    query = f"SELECT id, name__v, filename__v, document_number__v, major_version_number__v, minor_version_number__v FROM allversions documents WHERE {condition}"
    headers = {"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json", "Authorization": session_id}
    first = api_request(HTTP.post(f"{api_root}/{api_version}/query", data={"q": query}, headers=headers, timeout=60), "Document version query")
    records = sorted(fetch_all_pages(first, api_root, headers, "Document version query page"), key=lambda row: (int(row["major_version_number__v"]), int(row["minor_version_number__v"])))
    if version == "latest":
        records = records[-1:]
    elif version != "all":
        records = [row for row in records if f"{row['major_version_number__v']}.{row['minor_version_number__v']}" == version]
    if not records:
        raise ValueError(f"No version '{version}' found in Vault for {reference}")
    return records


def download_with_comments(reference: str, version: str = "all", output_folder: Path | None = None, connection: tuple[str, str, str] | None = None) -> list[Path]:
    """Download any document's version(s) as PDF with the Vault comments drawn beside each page."""
    api_root, api_version, session_id = connection or connect()
    if output_folder is None:
        configured = Path(os.environ.get("VEEVA_OUTPUT_FOLDER", "output"))
        output_folder = (configured if configured.is_absolute() else Path(__file__).parent / configured) / "with_comments"
    saved = []
    for document in find_document_versions(api_root, api_version, session_id, reference, version):
        label = f"{document['document_number__v']} v{document['major_version_number__v']}.{document['minor_version_number__v']}"
        try:
            saved.append(download_annotations(api_root, api_version, session_id, document, output_folder))
            print(f"Saved {label}: {saved[-1]}")
        except (requests.RequestException, RuntimeError, ValueError, OSError) as error:
            print(f"Skipped {label}: {error}")
    return saved


def add_comments_to_pdf(source: Path, destination: Path | None = None) -> Path:
    """Offline variant for a PDF already exported from Vault with annotations (no note titles available)."""
    destination = destination or source.with_name(f"{source.stem}_with_comments.pdf")
    write_file(destination, make_annotations_visible(source.read_bytes(), source.stem))
    return destination


def comments_cli(arguments: list[str]) -> None:
    parser = argparse.ArgumentParser(prog="veeva_download.py", description="Download Vault documents as PDF with comments beside each page.")
    target = parser.add_mutually_exclusive_group(required=True)
    target.add_argument("--with-comments", nargs="+", metavar="DOCUMENT", help="Document numbers or IDs to download from Vault")
    target.add_argument("--pdf", nargs="+", type=Path, metavar="FILE", help="Local Vault annotation PDFs to convert")
    parser.add_argument("--version", default="all", help="'all' (default), 'latest', or a version like 0.1")
    parser.add_argument("--out", type=Path, help="Output folder (default: <VEEVA_OUTPUT_FOLDER>/with_comments)")
    args = parser.parse_args(arguments)
    if args.pdf:
        for source in args.pdf:
            print(f"Saved {add_comments_to_pdf(source, args.out / f'{source.stem}_with_comments.pdf' if args.out else None)}")
        return
    connection = connect()
    for reference in args.with_comments:
        try:
            download_with_comments(reference, args.version, args.out, connection)
        except (requests.RequestException, RuntimeError, ValueError) as error:
            print(f"Skipped {reference}: {error}")


def write_download_manifest(rows: list[dict[str, str]], input_folder: Path) -> None:
    input_folder.mkdir(parents=True, exist_ok=True)
    with (input_folder / "veeva_download_manifest.csv").open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=MANIFEST_FIELDS)
        writer.writeheader()
        writer.writerows(rows)
    print(f"Download manifest: {input_folder / 'veeva_download_manifest.csv'}")


def main() -> None:
    if any(argument in ("--with-comments", "--pdf") for argument in sys.argv[1:]):
        comments_cli(sys.argv[1:])
        return
    load_env_file(Path(__file__).with_name(".env"))
    configure_proxy()
    auth_url = required_config("AUTH_URL")
    api_version = os.environ.get("VEEVA_API_VERSION", "v26.2").strip()
    username = required_config("VEEVA_USERNAME")
    password = required_config("VEEVA_PASSWORD")
    input_folder = Path(required_config("VEEVA_INPUT_FOLDER"))
    search = sys.argv[1] if len(sys.argv) == 2 else os.environ.get("VEEVA_DOCUMENT_NAME_CONTAINS", "").strip()
    if not search:
        print('Usage: python veeva_download.py "<document name search text>"')
        raise SystemExit(2)
    session_id, api_root = authenticate(auth_url, username, password)
    get_metadata(api_root, api_version, session_id)
    documents = query_documents(api_root, api_version, session_id, search)
    if not documents:
        print(f"No document versions matched: {search}")
        return
    errors = (requests.RequestException, RuntimeError, ValueError, OSError)
    rows: list[dict[str, str]] = []
    audit_cache: dict[str, Any] = {}
    downloaded = 0
    for document in documents:
        filename_v = str(document.get("filename__v") or "")
        doc_number = str(document.get("document_number__v", ""))
        version = f"{document.get('major_version_number__v')}.{document.get('minor_version_number__v')}"
        row = {"document_number": doc_number, "document_name": str(document.get("name__v", "")), "filename__v": filename_v, "version": version, "document_id": str(document.get("id", "")), "status": "FAILED", "downloaded_file": "", "error": "", "annotation_status": "", "annotation_file": "", "audit_status": "", "audit_file": ""}
        try:
            destination = download_document_version(api_root, api_version, session_id, document, input_folder)
            row["status"] = "DOWNLOADED"
            row["downloaded_file"] = str(destination)
            downloaded += 1
        except errors as error:
            row["error"] = str(error)
            printable = filename_v.encode("ascii", errors="backslashreplace").decode("ascii")
            print(f"Skipped {doc_number} v{version} filename__v={printable or '(not set)'}: {error}")
        try:
            row["annotation_file"] = str(download_annotations(api_root, api_version, session_id, document, input_folder))
            row["annotation_status"] = "DOWNLOADED"
        except errors as error:
            row["annotation_status"] = f"FAILED: {error}"
        try:
            row["audit_file"] = str(download_audit_trail(api_root, api_version, session_id, document, input_folder, audit_cache))
            row["audit_status"] = "DOWNLOADED"
        except errors as error:
            row["audit_status"] = f"FAILED: {error}"
        rows.append(row)
    write_download_manifest(rows, input_folder)
    annotations = sum(row["annotation_status"] == "DOWNLOADED" for row in rows)
    audit_count = sum(row["audit_status"] == "DOWNLOADED" for row in rows)
    print(f"Finished: {downloaded} downloaded, {len(rows) - downloaded} failed/unavailable out of {len(rows)} versions.")
    print(f"Annotations: {annotations}/{len(rows)} versions; audit trails: {audit_count}/{len(rows)} versions.")


if __name__ == "__main__":
    main()
