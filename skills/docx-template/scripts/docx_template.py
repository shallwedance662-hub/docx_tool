"""Inspect and edit copies of DOCX templates through desktop Microsoft Word."""

import argparse
from contextlib import closing, contextmanager
from hashlib import file_digest
import json
from math import isfinite
from pathlib import Path
import re
import shutil
import sys
from tempfile import TemporaryDirectory


HEADER_TYPES = ((1, "primary"), (2, "first"), (3, "even"))
CONTROL = re.compile(r"[\x00-\x08\x0a-\x1f\x7f\u2028\u2029]")
WD_UNDEFINED = 9999999
WD_COLOR_AUTOMATIC = -16777216
LINE_SPACING_RULES = {"single": 0, "one_and_half": 1, "double": 2}
FONT_OVERRIDES = {"font_latin", "font_east_asian", "font_size_pt", "font_color"}
FONT_ALIASES = {
    "宋体": "simsun", "黑体": "simhei", "仿宋": "fangsong", "楷体": "kaiti",
    "微软雅黑": "microsoft yahei", "等线": "dengxian",
}
NUMERIC_OVERRIDES = {
    "font_size_pt": (1, 1638),
    "first_line_indent_chars": (-100, 100),
    "space_after_lines": (0, 100),
}


class TemplateError(Exception):
    pass


def word_items(collection):
    for index in range(1, collection.Count + 1):
        yield index, collection.Item(index)


@contextmanager
def word_document(path, read_only):
    import win32com.client

    app = win32com.client.DispatchEx("Word.Application")
    try:
        app.Visible = False
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        options = app.Options
        links_at_open = options.UpdateLinksAtOpen
        links_at_print = options.UpdateLinksAtPrint
        try:
            options.UpdateLinksAtOpen = False
            options.UpdateLinksAtPrint = False
            doc = app.Documents.Open(
                FileName=str(path), ConfirmConversions=False, ReadOnly=read_only,
                AddToRecentFiles=False, NoEncodingDialog=True,
            )
            try:
                if not read_only and doc.ReadOnly:
                    raise TemplateError("Word opened the working copy read-only.")
                yield doc
            finally:
                doc.Close(SaveChanges=0)
        finally:
            options.UpdateLinksAtOpen = links_at_open
            options.UpdateLinksAtPrint = links_at_print
    finally:
        app.Quit(SaveChanges=0)


def shape_stories(shapes, prefix, warnings):
    from pywintypes import com_error

    for index, shape in word_items(shapes):
        target = f"{prefix}/shape{index}"
        try:
            if shape.Type == 6:  # msoGroup
                yield from shape_stories(shape.GroupItems, target, warnings)
                continue
            if shape.Type == 20:  # msoCanvas
                yield from shape_stories(shape.CanvasItems, target, warnings)
                continue
            frame = shape.TextFrame
            if not frame.HasText and shape.Type != 17:  # msoTextBox
                continue
            if frame.Previous is not None or frame.Next is not None:
                warnings.append(f"{target}: linked text frame omitted")
                continue
            yield target, frame.TextRange, shape.Name
        except com_error:
            warnings.append(f"{target}: Word could not inspect the shape text")


def stories(doc, warnings):
    yield "body", doc.Content, None
    yield from shape_stories(doc.Shapes, "body", warnings)
    for section_index, section in word_items(doc.Sections):
        for kind, collection in (("header", section.Headers), ("footer", section.Footers)):
            for type_index, label in HEADER_TYPES:
                part = collection.Item(type_index)
                if not part.Exists or (section_index > 1 and part.LinkToPrevious):
                    continue
                prefix = f"section{section_index}/{kind}-{label}"
                scope = part.Range
                yield prefix, scope, None
                yield from shape_stories(scope.ShapeRange, prefix, warnings)


def paragraph_text(word_range):
    word_range.TextRetrievalMode.IncludeHiddenText = True
    word_range.TextRetrievalMode.IncludeFieldCodes = True
    return word_range.Text or ""


def paragraphs(doc, warnings, targets=None):
    for prefix, story, shape in stories(doc, warnings):
        for index, paragraph in word_items(story.Paragraphs):
            target = f"{prefix}/p{index}"
            if targets is not None and target not in targets:
                continue
            scope = paragraph.Range
            text = paragraph_text(scope).rstrip("\r\x07")
            if targets is None and not text.strip() and prefix != "body":
                continue
            yield {
                "target": target,
                "text": text,
                "style": paragraph.Style.NameLocal,
                **({"shape": shape} if shape else {}),
            }, scope


def read_plan(path):
    plan = json.loads(path.read_text(encoding="utf-8-sig"))
    if (not isinstance(plan, dict) or "template_sha256" not in plan
            or set(plan) - {"template_sha256", "edits", "body"}):
        raise TemplateError("The plan requires template_sha256 and supports edits and body.")
    digest, edits, body = plan["template_sha256"], plan.get("edits", []), plan.get("body")
    if not isinstance(digest, str) or not re.fullmatch(r"[0-9a-f]{64}", digest):
        raise TemplateError("Copy template_sha256 from the inspection manifest.")
    if not isinstance(edits, list) or (not edits and body is None):
        raise TemplateError("Provide an edits array, a body block, or both.")
    for index, edit in enumerate(edits, 1):
        if not isinstance(edit, dict) or set(edit) != {"target", "old", "new"} or any(
            not isinstance(value, str) for value in edit.values()
        ):
            raise TemplateError(f"Edit {index} requires string target, old and new values.")
        if not edit["target"] or not edit["old"].strip() or edit["old"] == edit["new"]:
            raise TemplateError(f"Edit {index} requires an old value and a different new value.")
        if CONTROL.search(edit["old"]) or CONTROL.search(edit["new"]):
            raise TemplateError(f"Edit {index} must stay inside a single paragraph.")
    if body is not None:
        validate_body(body, edits)
    return digest, edits, body


def validate_body(body, edits):
    if (not isinstance(body, dict) or not {"target", "old", "paragraphs"} <= body.keys()
            or body.keys() - {"target", "old", "paragraphs", "format"}):
        raise TemplateError("body requires target, old, and paragraphs, and accepts format.")
    target, old, texts = body["target"], body["old"], body["paragraphs"]
    if not isinstance(target, str) or not re.fullmatch(r"body/p[1-9]\d*", target):
        raise TemplateError("The body target must be a main-body paragraph ID.")
    if any(edit["target"] == target for edit in edits):
        raise TemplateError("Use the body target only in body, not in edits.")
    if not isinstance(old, str) or CONTROL.search(old):
        raise TemplateError("body.old must contain the complete text of the sample paragraph.")
    if not isinstance(texts, list) or not texts or any(
        not isinstance(text, str) or not text.strip() or CONTROL.search(text) for text in texts
    ):
        raise TemplateError("body.paragraphs must contain non-empty single-paragraph strings.")
    formatting = body.get("format", {})
    if not isinstance(formatting, dict) or formatting.keys() - (
        FONT_OVERRIDES | NUMERIC_OVERRIDES.keys() | {"line_spacing"}
    ):
        raise TemplateError("body.format contains an unsupported format option.")
    for key, value in formatting.items():
        if key in NUMERIC_OVERRIDES:
            low, high = NUMERIC_OVERRIDES[key]
            valid = type(value) in (int, float) and low <= value <= high and isfinite(value)
        elif key == "font_color":
            valid = isinstance(value, str) and bool(re.fullmatch(r"#[0-9a-fA-F]{6}", value))
        elif key == "line_spacing":
            valid = isinstance(value, str) and value in LINE_SPACING_RULES
        else:
            valid = isinstance(value, str) and bool(value.strip()) and not CONTROL.search(value)
        if not valid:
            raise TemplateError(f"Invalid value for body.format.{key}.")


def word_length(text):
    return len(text.encode("utf-16-le")) // 2


def subrange(scope, start, end):
    match = scope.Duplicate
    match.SetRange(start, end)
    return match


def paragraph_format(item, scope):
    formatting = scope.ParagraphFormat
    rule = formatting.LineSpacingRule
    metrics = {
        "style": item["style"],
        "first_line_indent_pt": round(formatting.FirstLineIndent, 3),
        "first_line_indent_chars": round(formatting.CharacterUnitFirstLineIndent, 3),
        "line_spacing_rule": rule,
        "space_before_pt": round(formatting.SpaceBefore, 3),
        "space_after_pt": round(formatting.SpaceAfter, 3),
        "space_before_lines": round(formatting.LineUnitBefore, 3),
        "space_after_lines": round(formatting.LineUnitAfter, 3),
        "auto_space_before": bool(formatting.SpaceBeforeAuto),
        "auto_space_after": bool(formatting.SpaceAfterAuto),
    }
    if rule in (3, 4, 5):  # At least, exactly, or multiple
        metrics["line_spacing_pt"] = round(formatting.LineSpacing, 3)
    return metrics


def font_format(scope):
    font = scope.Font
    color = font.Color
    if color == WD_UNDEFINED:
        color = "mixed"
    elif color == WD_COLOR_AUTOMATIC:
        color = "automatic"
    else:
        # Word gives an RGB value with the red channel in the low byte.
        rgb = font.TextColor.RGB & 0xFFFFFF
        color = f"#{rgb & 255:02X}{(rgb >> 8) & 255:02X}{rgb >> 16:02X}"
    size = font.Size
    return {
        "font_latin": font.NameAscii or "mixed",
        "font_east_asian": font.NameFarEast or "mixed",
        "font_size_pt": "mixed" if size == WD_UNDEFINED else size,
        "font_color": color,
    }


def inspect_paragraph(item, scope):
    text_end = min(scope.Start + word_length(item["text"]), scope.End)
    return {
        **item,
        "paragraph_format": paragraph_format(item, scope),
        "text_format": font_format(subrange(scope, scope.Start, text_end) if item["text"] else scope),
    }


def apply_edits(doc, edits):
    wanted = {edit["target"] for edit in edits}
    targets = {
        item["target"]: (item, scope)
        for item, scope in paragraphs(doc, [], targets=wanted)
    }
    changes = {}
    for number, edit in enumerate(edits, 1):
        target, old = edit["target"], edit["old"]
        if target not in targets:
            raise TemplateError(f"Edit {number}: unknown target {target}.")
        item, scope = targets[target]
        text = item["text"]
        offset = text.find(old)
        if offset < 0 or text.find(old, offset + 1) >= 0:
            raise TemplateError(f"Edit {number}: old text must occur exactly once in {target}.")
        if scope.Fields.Count or scope.Revisions.Count:
            raise TemplateError(f"Edit {number}: {target} contains fields or tracked revisions.")
        start = scope.Start + word_length(text[:offset])
        end = start + word_length(old)
        match = subrange(scope, start, end)
        if end > scope.End or paragraph_text(match) != old or match.InlineShapes.Count:
            raise TemplateError(f"Edit {number}: Word could not isolate plain text in {target}.")
        operations = changes.setdefault(target, [])
        if any(start < other_end and other_start < end for other_start, other_end, _, _ in operations):
            raise TemplateError(f"Edit {number} overlaps another edit in {target}.")
        operations.append((start, end, offset, edit))

    expected = {}
    for target, operations in changes.items():
        item, scope = targets[target]
        text = item["text"]
        replacements = []
        parts = []
        length = cursor = 0
        for start, end, offset, edit in sorted(operations, key=lambda operation: operation[0]):
            unchanged = text[cursor:offset]
            parts.append(unchanged)
            length += word_length(unchanged)
            if edit["new"]:
                original = font_format(subrange(scope, start, end))
                if "mixed" in original.values():
                    raise TemplateError(f"{target}: split edits at font, size or color changes.")
                replacements.append((length, edit["new"], original))
                parts.append(edit["new"])
                length += word_length(edit["new"])
            cursor = offset + len(edit["old"])
        parts.append(text[cursor:])
        expected[target] = {
            "text": "".join(parts),
            "paragraph_format": paragraph_format(item, scope),
            "replacements": replacements,
        }

    operations = [operation for group in changes.values() for operation in group]
    tracking = doc.TrackRevisions
    doc.TrackRevisions = False
    try:
        # Apply from the end so replacements do not shift the remaining offsets.
        for start, end, _, edit in sorted(operations, key=lambda operation: operation[0], reverse=True):
            target = edit["target"]
            _, scope = targets[target]
            match = subrange(scope, start, end)
            if paragraph_text(match) != edit["old"]:
                raise TemplateError(f"The text of {target} shifted during editing.")
            match.Text = edit["new"]
    finally:
        doc.TrackRevisions = tracking
    return expected


def apply_body_format(scope, font_range, overrides, baseline, expected_font):
    font = font_range.Font
    para = scope.ParagraphFormat
    font_keys = {"font_latin": "NameAscii", "font_east_asian": "NameFarEast", "font_size_pt": "Size"}
    for key, attr in font_keys.items():
        if key in overrides:
            setattr(font, attr, overrides[key])
            expected_font[key] = overrides[key]
    if "font_color" in overrides:
        color = overrides["font_color"].upper()
        red, green, blue = bytes.fromhex(color[1:])
        font.Color = red | (green << 8) | (blue << 16)
        expected_font["font_color"] = color
    if "font_size_pt" in overrides and baseline["first_line_indent_chars"]:
        baseline.pop("first_line_indent_pt", None)
    if "first_line_indent_chars" in overrides:
        para.CharacterUnitFirstLineIndent = overrides["first_line_indent_chars"]
        baseline["first_line_indent_chars"] = overrides["first_line_indent_chars"]
        baseline.pop("first_line_indent_pt", None)
    if "line_spacing" in overrides:
        rule = LINE_SPACING_RULES[overrides["line_spacing"]]
        para.LineSpacingRule = rule
        baseline["line_spacing_rule"] = rule
        baseline.pop("line_spacing_pt", None)
    if "space_after_lines" in overrides:
        # A paragraph gap is expressed as space after each paragraph.
        para.SpaceBeforeAuto = False
        para.SpaceAfterAuto = False
        para.SpaceBefore = 0
        para.LineUnitAfter = overrides["space_after_lines"]
        baseline.update(space_before_pt=0, space_before_lines=0, auto_space_before=False,
                        space_after_lines=overrides["space_after_lines"], auto_space_after=False)
        baseline.pop("space_after_pt", None)


def apply_body(doc, body, expected):
    target = body["target"]
    sample = next(paragraphs(doc, [], targets={target}), None)
    if sample is None or sample[0]["text"] != body["old"]:
        raise TemplateError(f"{target}: body.old must match the full sample paragraph.")
    item, scope = sample
    if scope.Information(12) or scope.Fields.Count or scope.Revisions.Count or scope.InlineShapes.Count:
        raise TemplateError(f"{target}: use a plain body paragraph outside tables.")
    start = scope.Start
    sample_text = subrange(scope, start, start + word_length(item["text"]))
    if paragraph_text(sample_text) != item["text"]:
        raise TemplateError(f"{target}: could not isolate the body sample text.")
    baseline = paragraph_format(item, scope)
    font = font_format(sample_text if item["text"] else scope)
    overrides = body.get("format", {})
    if any(value == "mixed" and key not in overrides for key, value in font.items()):
        raise TemplateError(f"{target}: choose a uniformly formatted sample or specify the mixed attributes in body.format.")

    first = int(target.removeprefix("body/p"))
    extra = len(body["paragraphs"]) - 1
    shifted = {}
    for key, value in expected.items():
        if key.startswith("body/p") and int(key.removeprefix("body/p")) > first:
            key = f"body/p{int(key.removeprefix('body/p')) + extra}"
        shifted[key] = value

    tracking = doc.TrackRevisions
    doc.TrackRevisions = False
    try:
        sample_text.Text = "\r".join(body["paragraphs"])
        replacements = {f"body/p{first + offset}": text for offset, text in enumerate(body["paragraphs"])}
        for item, scope in paragraphs(doc, [], targets=replacements):
            key = item["target"]
            text = replacements[key]
            if item["text"] != text:
                raise TemplateError(f"{key}: Word did not insert the requested body paragraph.")
            desired_paragraph = baseline.copy()
            desired_font = font.copy()
            font_range = subrange(scope, scope.Start, scope.Start + word_length(text))
            apply_body_format(scope, font_range, overrides, desired_paragraph, desired_font)
            shifted[key] = {"text": text, "paragraph_format": desired_paragraph,
                            "replacements": [(0, text, desired_font)]}
        if replacements.keys() - shifted.keys():
            raise TemplateError(f"{target}: Word did not create all requested body paragraphs.")
    finally:
        doc.TrackRevisions = tracking
    return shifted, list(replacements)


def require_same_format(target, expected, actual):
    for field, value in expected.items():
        found = actual.get(field)
        if found == value:
            continue
        if field in {"font_latin", "font_east_asian"} and isinstance(found, str):
            if FONT_ALIASES.get(found, found.casefold()) == FONT_ALIASES.get(value, value.casefold()):
                continue
        raise TemplateError(f"{target}: expected {field} {value!r}, found {found!r}.")


def verify_edits(doc, expected):
    checked = {}
    for item, scope in paragraphs(doc, [], targets=expected):
        target = item["target"]
        baseline = expected[target]
        if item["text"] != baseline["text"]:
            raise TemplateError(f"The saved text in {target} differs from the edit plan.")
        formatting = paragraph_format(item, scope)
        require_same_format(target, baseline["paragraph_format"], formatting)
        fonts = []
        for offset, replacement, original in baseline["replacements"]:
            start = scope.Start + offset
            actual = font_format(subrange(scope, start, start + word_length(replacement)))
            require_same_format(target, original, actual)
            fonts.append(actual)
        checked[target] = {"paragraph_format": formatting, "replacement_formats": fonts}
    if missing := expected.keys() - checked.keys():
        raise TemplateError(f"Could not verify saved targets: {', '.join(sorted(missing))}.")
    return checked


def export_pdf(doc, destination):
    doc.Repaginate()
    doc.ExportAsFixedFormat(str(destination), 17, OpenAfterExport=False, Item=0)


def render_pages(pdf, requested):
    import pypdfium2 as pdfium

    with pdfium.PdfDocument(pdf) as document:
        count = len(document)
        outputs = {}
        for number in requested:
            if number > count:
                continue
            with closing(document[number - 1]) as page:
                scale = min(2, 1600 / max(page.get_size()))
                with closing(page.render(scale=scale)) as bitmap:
                    name = f"page-{number:03}.png"
                    with bitmap.to_pil() as image:
                        image.save(pdf.parent / name)
                    outputs[str(number)] = name
    return {
        "pdf": pdf.name, "page_count": count, "pages": outputs,
        "omitted_pages": [number for number in requested if number > count],
    }


def run(args):
    source = args.template.resolve(strict=True)
    if not source.is_file() or source.suffix.lower() != ".docx":
        raise TemplateError("Select a .docx template.")
    destination = args.out.absolute()
    if destination.exists():
        raise TemplateError(f"Output already exists: {destination}")
    if not destination.parent.is_dir():
        raise TemplateError(f"Create the output parent folder first: {destination.parent}")
    inspecting = args.action == "inspect"
    if not inspecting:
        expected, edits, body = read_plan(args.plan)

    with TemporaryDirectory(prefix="docx-template-", dir=destination.parent) as temp:
        stage = Path(temp) / "bundle"
        stage.mkdir()
        working_copy = stage / "document.docx"
        shutil.copyfile(source, working_copy)
        with working_copy.open("rb") as stream:
            digest = file_digest(stream, "sha256").hexdigest()
        if not inspecting and digest != expected:
            raise TemplateError("The template changed since inspection. Inspect it again.")
        pdf = stage / "preview.pdf"
        summary = {"template_sha256": digest}
        if inspecting:
            with word_document(working_copy, read_only=True) as doc:
                warnings = []
                summary["paragraphs"] = [inspect_paragraph(item, scope) for item, scope in paragraphs(doc, warnings)]
                summary["warnings"] = warnings
                export_pdf(doc, pdf)
            working_copy.unlink()
        else:
            with word_document(working_copy, read_only=False) as doc:
                expected_formatting = apply_edits(doc, edits) if edits else {}
                if body is not None:
                    expected_formatting, body_targets = apply_body(doc, body, expected_formatting)
                    summary["body_targets"] = body_targets
                doc.Save()
            with word_document(working_copy, read_only=True) as doc:
                summary["format_checks"] = verify_edits(doc, expected_formatting)
                export_pdf(doc, pdf)
            summary["document"] = working_copy.name
            summary["applied_targets"] = [edit["target"] for edit in edits]
        summary.update(render_pages(pdf, args.pages))
        manifest = "manifest.json" if inspecting else "result.json"
        (stage / manifest).write_text(json.dumps(summary, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        stage.rename(destination)
    print(destination / manifest)


def page_list(value):
    try:
        pages = sorted({int(part) for part in value.split(",")})
        if pages[0] > 0:
            return pages
    except ValueError:
        pass
    raise argparse.ArgumentTypeError("Use positive page numbers separated by commas, such as 1,2,5.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="action", required=True)
    inspect = commands.add_parser("inspect", help="Generate editable paragraph IDs and visual previews.")
    apply = commands.add_parser("apply", help="Apply a JSON edit plan to a copy and render the result.")
    for command in (inspect, apply):
        command.add_argument("template", type=Path)
        command.add_argument("--out", type=Path, required=True, help="A new output directory.")
        command.add_argument("--pages", type=page_list, default=[1, 2], help="Pages to export as PNGs (default: 1,2).")
    apply.add_argument("plan", type=Path)
    args = parser.parse_args()
    if sys.platform != "win32":
        parser.exit(1, "This skill requires Windows and desktop Microsoft Word.\n")
    try:
        run(args)
    except ImportError as exc:
        parser.exit(1, f"Install the skill's requirements.txt first. {exc}\n")
    except Exception as exc:
        parser.exit(1, f"DOCX template operation failed: {exc}\n")


if __name__ == "__main__":
    # Windows redirects may use a legacy code page that can't represent file names.
    sys.stdout.reconfigure(errors="backslashreplace")
    sys.stderr.reconfigure(errors="backslashreplace")
    main()
