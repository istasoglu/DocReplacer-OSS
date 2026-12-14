"""DocReplacer engine: safe copy, phrase and header-image replacement across .docx files, ZIP."""
import json
import os
import re
import shutil
import sys
import unicodedata
import uuid
import zipfile
from pathlib import Path

from docx import Document

APP_NAME = "DocReplacer"
APP_VERSION = "3.0"
SETTINGS_DIR = Path(os.getenv("LOCALAPPDATA", Path.home())) / APP_NAME
SETTINGS_FILE = SETTINGS_DIR / "settings.json"
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp"}

INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def load_app_settings():
    for path in (SETTINGS_FILE,):
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except (OSError, ValueError, TypeError):
            continue
    return {}


def save_app_settings(data):
    temp = SETTINGS_FILE.with_suffix(".tmp")
    try:
        SETTINGS_DIR.mkdir(parents=True, exist_ok=True)
        temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(temp, SETTINGS_FILE)
    except OSError:
        try:
            temp.unlink(missing_ok=True)
        except OSError:
            pass


def normalized(text):
    return unicodedata.normalize("NFC", text)


def same_name(left, right):
    return normalized(left).strip().casefold() == normalized(right).strip().casefold()


def resolve_dropped_path(value):
    path = Path(value).expanduser().resolve()
    if path.is_file():
        return path.parent
    return path


def iter_table_paragraphs(tables):
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs
                yield from iter_table_paragraphs(cell.tables)


def inspect_folder(folder):
    """Basic facts about a source folder: its resolved path and how many .docx files it holds."""
    folder = Path(folder).resolve()
    if not folder.is_dir():
        raise NotADirectoryError(f"Folder not found: {folder}")
    return {"folder": folder, "docx": len(collect_docx(folder))}


def clean_folder_component(name):
    cleaned = INVALID_FILENAME_CHARS.sub("-", normalized(name)).strip().rstrip(".")
    if not cleaned:
        raise ValueError("The new phrase does not make a valid folder name.")
    return cleaned


def copy_name_for(source_folder, old_phrase, new_phrase):
    """Name of the new copy: the source name with the phrase swapped, or "<source> - <new>"."""
    source_name = Path(source_folder).name
    new_part = clean_folder_component(new_phrase)
    if old_phrase and re.search(re.escape(old_phrase), source_name, re.IGNORECASE):
        return clean_folder_component(case_replace(source_name, old_phrase, new_part))
    return f"{source_name} - {new_part}"


def case_replace(text, old_name, new_name):
    def replacement(match):
        return matched_replacement(match.group(0), new_name)

    return re.sub(re.escape(old_name), replacement, text, flags=re.IGNORECASE)


def matched_replacement(found, new_name):
    if found.isupper():
        return new_name.upper()
    if found.islower():
        return new_name.lower()
    return new_name


def replace_paragraph(paragraph, old_name, new_name):
    if not old_name or not paragraph.runs:
        return False
    full_text = "".join(run.text for run in paragraph.runs)
    matches = list(re.finditer(re.escape(old_name), full_text, re.IGNORECASE))
    if not matches:
        return False

    spans = []
    cursor = 0
    for index, run in enumerate(paragraph.runs):
        end = cursor + len(run.text)
        spans.append((cursor, end, index))
        cursor = end

    def locate(position):
        for start, end, index in spans:
            if start <= position < end:
                return index, position - start
        raise IndexError(f"Text position could not be mapped to a Word run: {position}")

    # Work right-to-left so replacing a longer/shorter name never invalidates
    # the offsets of matches that still need to be processed.
    for match in reversed(matches):
        start_run, start_offset = locate(match.start())
        end_run, end_offset = locate(match.end() - 1)
        end_offset += 1
        replacement = matched_replacement(match.group(0), new_name)
        if start_run == end_run:
            text = paragraph.runs[start_run].text
            paragraph.runs[start_run].text = text[:start_offset] + replacement + text[end_offset:]
            continue
        first_text = paragraph.runs[start_run].text
        last_text = paragraph.runs[end_run].text
        paragraph.runs[start_run].text = first_text[:start_offset] + replacement
        for index in range(start_run + 1, end_run):
            paragraph.runs[index].text = ""
        paragraph.runs[end_run].text = last_text[end_offset:]
    return True


def replace_tables(tables, old_name, new_name):
    changed = False
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    changed = replace_paragraph(paragraph, old_name, new_name) or changed
                changed = replace_tables(cell.tables, old_name, new_name) or changed
    return changed


def replace_docx(file_path, old_name, new_name, logo_path=None):
    doc = Document(str(file_path))
    name_changed = False
    logo_changed = False

    for paragraph in doc.paragraphs:
        name_changed = replace_paragraph(paragraph, old_name, new_name) or name_changed
    name_changed = replace_tables(doc.tables, old_name, new_name) or name_changed

    seen_parts = set()
    for section in doc.sections:
        for container in (section.header, section.footer):
            for paragraph in container.paragraphs:
                name_changed = replace_paragraph(paragraph, old_name, new_name) or name_changed
            name_changed = replace_tables(container.tables, old_name, new_name) or name_changed

        if logo_path:
            header_part = section.header.part
            if id(header_part) in seen_parts:
                continue
            seen_parts.add(id(header_part))
            for relationship in header_part.rels.values():
                if "image" in relationship.reltype:
                    with open(logo_path, "rb") as logo_file:
                        relationship.target_part._blob = logo_file.read()
                    logo_changed = True

    if name_changed or logo_changed:
        doc.save(str(file_path))

    new_path = Path(file_path)
    new_filename = case_replace(new_path.name, old_name, new_name)
    renamed = new_filename != new_path.name
    if renamed:
        target = new_path.with_name(new_filename)
        if target.exists():
            raise FileExistsError(f"Could not rename the file, the target already exists: {target}")
        new_path.rename(target)
        new_path = target

    return {
        "name": name_changed,
        "logo": logo_changed,
        "renamed": renamed,
        "path": new_path,
    }


def collect_docx(folder):
    paths = []
    for root_dir, dirs, files in os.walk(folder):
        dirs[:] = [d for d in dirs if not d.startswith("_backup_")]
        for filename in files:
            if filename.lower().endswith(".docx") and not filename.startswith("~$"):
                paths.append(Path(root_dir) / filename)
    paths.sort(key=lambda path: normalized(str(path.relative_to(folder))).casefold())
    return paths


def next_zip_path(folder):
    folder = Path(folder).resolve()
    candidate = folder.parent / f"{folder.name}.zip"
    counter = 2
    while candidate.exists():
        candidate = folder.parent / f"{folder.name} ({counter}).zip"
        counter += 1
    return candidate


def create_finished_zip(folder):
    folder = Path(folder).resolve()
    if not folder.is_dir():
        raise NotADirectoryError(f"Folder to zip not found: {folder}")
    zip_path = next_zip_path(folder)
    try:
        with zipfile.ZipFile(
            zip_path, mode="x", compression=zipfile.ZIP_DEFLATED, compresslevel=6
        ) as archive:
            archive.write(folder, folder.name)
            for root_dir, dirs, files in os.walk(folder):
                root_path = Path(root_dir)
                for directory in dirs:
                    directory_path = root_path / directory
                    archive.write(directory_path, directory_path.relative_to(folder.parent))
                for filename in files:
                    file_path = root_path / filename
                    archive.write(file_path, file_path.relative_to(folder.parent))
        return zip_path
    except Exception:
        if zip_path.exists():
            zip_path.unlink()
        raise


def copy_target_for(source_folder, old_phrase, new_phrase):
    source_folder = Path(source_folder).resolve()
    if same_name(old_phrase, new_phrase):
        raise ValueError("The new phrase is the same as the old one.")
    target = source_folder.with_name(copy_name_for(source_folder, old_phrase, new_phrase))
    if target == source_folder:
        raise ValueError("The copy would have the same name as the source folder.")
    if target.exists():
        raise FileExistsError(f"The target folder for the new copy already exists: {target}")
    return target


def make_source_copy(source_folder, old_phrase, new_phrase):
    source_folder = Path(source_folder).resolve()
    if not collect_docx(source_folder):
        raise FileNotFoundError("The source folder has no .docx documents to prepare.")
    target = copy_target_for(source_folder, old_phrase, new_phrase)
    work_folder = source_folder.parent / f".docflow-copy-{uuid.uuid4().hex}"
    try:
        shutil.copytree(
            source_folder,
            work_folder,
            ignore=shutil.ignore_patterns(
                "_backup_*", ".replacerx-*", ".docflow-*", "__pycache__", "~$*"
            ),
        )
        work_folder.rename(target)
        return target
    except Exception:
        if work_folder.exists():
            shutil.rmtree(work_folder)
        raise


def docx_contains(file_path, phrase):
    """True if the phrase still appears in the body, tables, headers or footers of a .docx."""
    if not phrase:
        return False
    pattern = re.compile(re.escape(normalized(phrase)), re.IGNORECASE)
    doc = Document(str(file_path))
    paragraphs = list(doc.paragraphs) + list(iter_table_paragraphs(doc.tables))
    for section in doc.sections:
        for container in (section.header, section.footer):
            paragraphs += list(container.paragraphs) + list(iter_table_paragraphs(container.tables))
    return any(pattern.search(normalized(p.text)) for p in paragraphs)


def prepare_copy(source_folder, old_phrase, new_phrase, logo=None, log=None, progress=None, make_zip=True):
    """Copy the source folder, replace the phrase (and header images) in every .docx, verify, ZIP.

    The source folder is never modified. Returns dict(ok, folder, zip, changed, unchanged, failed, leftover).
    """
    log = log or (lambda text, tag="info": None)
    progress = progress or (lambda text: None)
    source_folder = Path(source_folder).resolve()
    progress("Copying the source folder...")
    finished_folder = make_source_copy(source_folder, old_phrase, new_phrase)
    log(f"Source left untouched: {source_folder.name}", "info")
    log(f"New copy: {finished_folder.name}\n", "ok")

    files = collect_docx(finished_folder)
    log(f"Found {len(files)} Word documents. Starting...\n", "info")
    changed = unchanged = failed = 0
    for index, file_path in enumerate(files, 1):
        progress(f"Processing {index}/{len(files)}")
        try:
            result = replace_docx(file_path, old_phrase, new_phrase, logo)
            if result["name"] or result["logo"] or result["renamed"]:
                changed += 1
                log(f"✓ {file_path.name}", "ok")
            else:
                unchanged += 1
        except Exception as exc:
            failed += 1
            log(f"✗ {file_path.name}: {exc}", "err")

    leftover = []
    if failed == 0:
        progress("Checking for leftovers...")
        for file_path in collect_docx(finished_folder):
            try:
                if docx_contains(file_path, old_phrase):
                    leftover.append(file_path.name)
            except Exception:
                pass
        if leftover:
            log(
                f"\n\"{old_phrase}\" is still in {len(leftover)} document(s), probably inside text boxes "
                f"or shapes that are not edited: {', '.join(leftover[:5])}" + (" ..." if len(leftover) > 5 else ""),
                "warn",
            )
        else:
            log(f"\nVerified: no document still contains \"{old_phrase}\".", "ok")

    zip_path = None
    if failed == 0 and make_zip:
        progress("Creating ZIP...")
        try:
            zip_path = create_finished_zip(finished_folder)
            log(f"\nZIP created:\n{zip_path.name}", "ok")
        except Exception as exc:
            log(f"\nCould not create the ZIP: {exc}", "warn")
    elif failed:
        log("\nSome documents failed, so no finished ZIP was created.", "warn")

    log(f"\nDone: {changed} changed, {unchanged} unchanged, {failed} failed.", "summary")
    return {
        "ok": failed == 0,
        "folder": finished_folder,
        "zip": zip_path,
        "changed": changed,
        "unchanged": unchanged,
        "failed": failed,
        "leftover": leftover,
    }


def match_key(text):
    return re.sub(r"[\W_]+", "", normalized(text).casefold())


def name_from_logo(path):
    name = re.sub(r"[_-]+", " ", Path(path).stem)
    return " ".join(name.split()).strip()
