"""Download client-listed Veeva versions, annotations, and audit trails, and organize them into a delivery folder."""
from __future__ import annotations

import argparse
import csv
import errno
import os
import shutil
import time
from pathlib import Path
from typing import Any

import openpyxl
import requests

import veeva_download as downloader
import sharepoint_upload
import zip_creator as organizer

ROOT = Path(__file__).resolve().parent
REQUIRED_COLUMNS = {"Document ID", "Document Number", "Major Version Number", "Minor Version Number"}
DOWNLOAD_ERRORS = (requests.RequestException, RuntimeError, ValueError, OSError, KeyError)


def project_path(value: str) -> Path:
    path = Path(value)
    return (path if path.is_absolute() else ROOT / path).resolve()


def require_project_path(path: Path, label: str) -> None:
    data_root = os.environ.get("VEEVA_DATA_ROOT", "").strip()
    roots = [ROOT] + ([Path(data_root).resolve()] if data_root else [])
    if not any(root in path.parents for root in roots):
        raise ValueError(f"Refusing to use {label} outside the project directory or VEEVA_DATA_ROOT: {path}")


def clean_folder(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)
    for child in path.iterdir():
        if child.is_dir() and not child.is_symlink():
            shutil.rmtree(child)
        else:
            child.unlink()


def read_version_list(path: Path) -> list[dict[str, Any]]:
    if not path.is_file():
        raise FileNotFoundError(f"Version-list workbook not found: {path}")
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    worksheet = workbook["All Versions"] if "All Versions" in workbook.sheetnames else workbook[workbook.sheetnames[0]]
    rows = worksheet.iter_rows(values_only=True)
    headers = next(rows, ())
    columns = {str(value).strip(): index for index, value in enumerate(headers) if value is not None}
    missing = REQUIRED_COLUMNS - columns.keys()
    if missing:
        raise ValueError(f"Workbook is missing required columns: {', '.join(sorted(missing))}")

    def version_part(value: Any) -> Any:
        return int(value) if isinstance(value, float) and value.is_integer() else value

    documents = []
    seen = set()
    for row in rows:
        document_id = row[columns["Document ID"]]
        number = row[columns["Document Number"]]
        major = version_part(row[columns["Major Version Number"]])
        minor = version_part(row[columns["Minor Version Number"]])
        if any(value is None for value in (document_id, number, major, minor)):
            continue
        key = (str(document_id), str(major), str(minor))
        if key in seen:
            continue
        seen.add(key)
        documents.append({"id": document_id, "document_number__v": str(number).strip(), "major_version_number__v": major, "minor_version_number__v": minor, "name__v": row[columns["Document Name"]] if "Document Name" in columns else "", "filename__v": row[columns["File Name"]] if "File Name" in columns else ""})
    if not documents:
        raise ValueError(f"No usable document-version rows found in {path}")
    return documents


def expand_to_all_versions(api_root: str, api_version: str, session_id: str, documents: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Add every earlier Vault version (minor and major) of each listed document, up to the highest listed version."""
    listed: dict[str, list[dict[str, Any]]] = {}
    for document in documents:
        document_id = str(document["id"]).strip()
        if not document_id.isdigit():
            raise ValueError(f"Document ID must be numeric: {document_id!r}")
        listed.setdefault(document_id, []).append(document)
    headers = {"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json", "Authorization": session_id}
    found: dict[str, list[dict[str, Any]]] = {}
    ids = list(listed)
    for start in range(0, len(ids), 200):
        query = "SELECT id, name__v, filename__v, document_number__v, major_version_number__v, minor_version_number__v FROM allversions documents WHERE id CONTAINS (" + ", ".join(ids[start:start + 200]) + ")"
        first = downloader.api_request(downloader.HTTP.post(f"{api_root}/{api_version}/query", data={"q": query}, headers=headers, timeout=120), "Version query")
        for record in downloader.fetch_all_pages(first, api_root, headers, "Version query page"):
            found.setdefault(str(record["id"]), []).append(record)

    def version_key(document: dict[str, Any]) -> tuple[int, int]:
        return int(document["major_version_number__v"]), int(document["minor_version_number__v"])

    expanded = []
    for document_id, rows in listed.items():
        limit = max(version_key(row) for row in rows)
        versions = {version_key(row): row for row in rows}
        for record in found.get(document_id, []):
            key = version_key(record)
            if key <= limit and key not in versions:
                versions[key] = {"id": document_id, "document_number__v": str(record.get("document_number__v") or rows[0]["document_number__v"]).strip(), "major_version_number__v": key[0], "minor_version_number__v": key[1], "name__v": f"{record.get('name__v') or ''} (v{key[0]}.{key[1]})", "filename__v": record.get("filename__v") or ""}
        expanded.extend(versions[key] for key in sorted(versions))
    return expanded


def read_previous_manifest(path: Path) -> dict[str, dict[str, str]]:
    if not path.is_file():
        return {}
    with path.open(newline="", encoding="utf-8-sig") as handle:
        return {f"{row['document_id']}|{row['version']}": row for row in csv.DictReader(handle)}


def write_manifest(rows: list[dict[str, str]], input_folder: Path) -> Path:
    manifest = input_folder / "veeva_download_manifest.csv"
    temporary = manifest.with_name(manifest.name + ".part")
    with temporary.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=downloader.MANIFEST_FIELDS)
        writer.writeheader()
        writer.writerows(rows)
    # Antivirus/indexers briefly lock freshly written files on Windows.
    for attempt in range(10):
        try:
            temporary.replace(manifest)
            break
        except PermissionError:
            if attempt == 9:
                raise PermissionError(f"Cannot replace {manifest}; close it if it is open in Excel") from None
            time.sleep(1)
    return manifest


def find_existing_download(input_folder: Path, document: dict[str, Any]) -> Path | None:
    number = str(document["document_number__v"])
    version = f"{document['major_version_number__v']}.{document['minor_version_number__v']}"
    folder = input_folder / number / "Source"
    prefix = f"{number}_v{version}_".casefold()
    if not folder.is_dir():
        return None
    return next((path for path in folder.iterdir() if path.is_file() and path.name.casefold().startswith(prefix) and path.stat().st_size > 0), None)


def nonempty(path: Path) -> bool:
    return path.is_file() and path.stat().st_size > 0


def show_progress(done: int, total: int, label: str = "") -> None:
    width = 30
    filled = width * done // total
    print(f"\rDownloading [{'#' * filled}{'-' * (width - filled)}] {done}/{total} {done * 100 // total:3d}% {label:<32.32}", end="", flush=True)


def is_storage_full(error: Exception) -> bool:
    return isinstance(error, OSError) and error.errno == errno.ENOSPC


def fetch_annotation_and_audit(api_root: str, api_version: str, session_id: str, document: dict[str, Any], input_folder: Path, result: dict[str, str], audit_cache: dict[str, Any]) -> None:
    annotation = downloader.annotation_path(input_folder, document)
    if result["status"] == "NO_CONTENT":
        result["annotation_status"] = "NO_CONTENT"
    elif nonempty(annotation):
        result["annotation_status"], result["annotation_file"] = "DOWNLOADED", str(annotation)
    else:
        try:
            result["annotation_file"] = str(downloader.download_annotations(api_root, api_version, session_id, document, input_folder))
            result["annotation_status"] = "DOWNLOADED"
        except DOWNLOAD_ERRORS as error:
            if is_storage_full(error):
                raise
            result["annotation_status"] = f"FAILED: {error}"
    audit = downloader.audit_trail_path(input_folder, document)
    if nonempty(audit):
        result["audit_status"], result["audit_file"] = "DOWNLOADED", str(audit)
    else:
        try:
            result["audit_file"] = str(downloader.download_audit_trail(api_root, api_version, session_id, document, input_folder, audit_cache))
            result["audit_status"] = "DOWNLOADED"
        except DOWNLOAD_ERRORS as error:
            if is_storage_full(error):
                raise
            result["audit_status"] = f"FAILED: {error}"


def run(clean: bool = False, start_index: int = 1, end_index: int | None = None, package: bool = True, upload: str | None = None, upload_proxy: bool | None = None) -> int:
    downloader.load_env_file(ROOT / ".env")
    downloader.configure_proxy()
    input_folder = project_path(downloader.required_config("VEEVA_INPUT_FOLDER"))
    output_root = project_path(downloader.required_config("VEEVA_OUTPUT_FOLDER"))
    workbook_path = project_path(downloader.required_config("VEEVA_VERSION_LIST"))
    request_id = downloader.required_config("VEEVA_REQUEST_ID")
    require_project_path(input_folder, "input folder")
    require_project_path(output_root, "output folder")
    require_project_path(workbook_path, "version-list workbook")
    if input_folder == output_root or input_folder in output_root.parents or output_root in input_folder.parents:
        raise ValueError("Input and output folders must be separate and non-overlapping")
    if not request_id or any(char in request_id for char in '<>:"/\\|?*'):
        raise ValueError("VEEVA_REQUEST_ID must be a non-empty folder-safe name")

    documents = read_version_list(workbook_path)
    auth_url = downloader.required_config("AUTH_URL")
    api_version = os.environ.get("VEEVA_API_VERSION", "v26.2").strip()
    session_id, api_root = downloader.authenticate(auth_url, downloader.required_config("VEEVA_USERNAME"), downloader.required_config("VEEVA_PASSWORD"))
    downloader.get_metadata(api_root, api_version, session_id)
    listed_count = len(documents)
    documents = expand_to_all_versions(api_root, api_version, session_id, documents)
    end_index = len(documents) if end_index is None else min(end_index, len(documents))
    if start_index < 1 or end_index < start_index:
        raise ValueError("Invalid version index range")
    print(f"Version list: {workbook_path}")
    print(f"Prepared {len(documents)} versions ({listed_count} listed plus earlier versions); processing rows {start_index}-{end_index}.")
    if clean:
        clean_folder(input_folder)
        clean_folder(output_root)
        print("Cleaned project input/output folders.")

    previous = read_previous_manifest(input_folder / "veeva_download_manifest.csv")

    results = []
    audit_cache: dict[str, Any] = {}
    storage_full = False
    batch_size = end_index - start_index + 1
    for index, document in enumerate(documents, start=1):
        number = str(document["document_number__v"])
        version = f"{document['major_version_number__v']}.{document['minor_version_number__v']}"
        key = f"{document['id']}|{version}"
        in_range = start_index <= index <= end_index
        if in_range:
            show_progress(index - start_index, batch_size, f"{number} v{version}")
        result = {"document_number": number, "document_name": str(document.get("name__v") or ""), "filename__v": str(document.get("filename__v") or ""), "version": version, "document_id": str(document["id"]), "status": "NOT_ATTEMPTED", "downloaded_file": "", "error": "", "annotation_status": "NOT_ATTEMPTED", "annotation_file": "", "audit_status": "NOT_ATTEMPTED", "audit_file": ""}
        if not in_range:
            result.update({field: value for field, value in previous.get(key, {}).items() if field in result and value})
        existing = find_existing_download(input_folder, document)
        if existing:
            result.update({"status": "DOWNLOADED", "downloaded_file": str(existing), "error": ""})
        elif in_range:
            try:
                destination = downloader.download_document_version(api_root, api_version, session_id, document, input_folder, verbose=False)
                result["status"] = "DOWNLOADED"
                result["downloaded_file"] = str(destination)
            except DOWNLOAD_ERRORS as error:
                # Earlier draft versions can exist in Vault without an uploaded file.
                if "Content file does not exist" in str(error):
                    result["status"] = "NO_CONTENT"
                    result["error"] = "Version has no content file in Vault"
                    print(f"\n[{index}/{len(documents)}] {number} v{version}: no content file in Vault; recorded in manifest")
                else:
                    result["status"] = "FAILED"
                    result["error"] = str(error)
                    results.append(result)
                    manifest = write_manifest(results, input_folder)
                    print(f"\n[{index}/{len(documents)}] FAILED {number} v{version}: {error}")
                    print(f"Stopping workflow: download failed at row {index}. No packaging or upload. Manifest: {manifest}")
                    return 1
        if in_range and not storage_full:
            try:
                fetch_annotation_and_audit(api_root, api_version, session_id, document, input_folder, result, audit_cache)
            except OSError as error:
                print(f"\n[{index}/{len(documents)}] FAILED annotation/audit {number} v{version}: {error}")
                storage_full = True
            if result["annotation_status"].startswith("FAILED") or result["audit_status"].startswith("FAILED"):
                print(f"\n[{index}/{len(documents)}] {number} v{version}: annotation={result['annotation_status']}; audit={result['audit_status']}")
        results.append(result)
        if in_range:
            show_progress(index - start_index + 1, batch_size, f"{number} v{version}")
        if (in_range and index % 25 == 0) or index == end_index or storage_full:
            manifest = write_manifest(results, input_folder)
            completed = sum(row["status"] == "DOWNLOADED" for row in results)
            print(f"\nCheckpoint {index}/{len(documents)}: {completed} downloaded; manifest: {manifest}")
        if storage_full:
            print("Stopping this batch after local storage reported no space.")
            break

    manifest = write_manifest(results, input_folder)
    downloaded = sum(row["status"] == "DOWNLOADED" for row in results)
    annotations = sum(row["annotation_status"] == "DOWNLOADED" for row in results)
    audit_count = sum(row["audit_status"] == "DOWNLOADED" for row in results)
    print(f"Downloads: {downloaded}/{len(documents)}; manifest: {manifest}")
    print(f"Annotations: {annotations}/{len(documents)} versions; audit trails: {audit_count}/{len(documents)} versions")
    if not package:
        return 0 if not storage_full else 1
    if downloaded == 0:
        raise RuntimeError("No source files downloaded; refusing to package an empty delivery")

    delivery = organizer.process(input_folder, request_id, output_root)
    with (delivery / "collection_tracker.csv").open(newline="", encoding="utf-8") as handle:
        copied = list(csv.DictReader(handle))
    mismatched = [row["output_file"] for row in copied if not Path(row["output_file"]).is_file() or Path(row["output_file"]).stat().st_size != Path(row["source_file"]).stat().st_size]
    if mismatched:
        raise RuntimeError(f"Delivery copy check failed for: {', '.join(mismatched)}")
    print(f"Delivery folder: {delivery}")
    print(f"Delivery check: OK ({len(copied)} files)")
    no_content = sum(row["status"] == "NO_CONTENT" for row in results)
    print(f"Versions without content in Vault: {no_content}")
    print(f"Download failures or not attempted: {len(documents) - downloaded - no_content}")
    destination = sharepoint_upload.deliver(delivery, upload, upload_proxy)
    if destination:
        print(f"SharePoint ({sharepoint_upload.upload_method(upload)}): {destination}")
    return 0 if downloaded + no_content == len(documents) and not storage_full else 1


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--clean", action="store_true", help="Clear configured project input/output contents before this run")
    parser.add_argument("--start-index", type=int, default=1, help="First 1-based workbook row to process")
    parser.add_argument("--end-index", type=int, help="Last 1-based workbook row to process")
    parser.add_argument("--no-package", action="store_true", help="Download/checkpoint only; package in a later run")
    parser.add_argument("--upload", choices=sharepoint_upload.UPLOAD_METHODS, help="Override SHAREPOINT_UPLOAD_METHOD from .env (graph, sync, none)")
    parser.add_argument("--upload-no-proxy", action="store_true", help="Override SHAREPOINT_USE_PROXY: no VEEVA_PROXY for the Graph upload")
    args = parser.parse_args()
    downloader.load_env_file(ROOT / ".env")
    try:
        upload = sharepoint_upload.upload_method(args.upload)
    except ValueError as error:
        raise SystemExit(str(error)) from None
    raise SystemExit(run(args.clean, args.start_index, args.end_index, not args.no_package, upload, False if args.upload_no_proxy else None))


if __name__ == "__main__":
    main()
