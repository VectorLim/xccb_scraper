"""Display rows for generated reports, independent of the Tk dashboard."""

from datetime import date, datetime

from openpyxl import load_workbook

from .workbook import activity_header

DOCUMENT_FIELDS = (
    ("result", "Flawless"),
    ("document", "Document ID"),
    ("manager", "Author Manager"),
    ("organization", "Organization"),
    ("phase", "Phase"),
    ("title", "Document"),
    ("submitted", "Submitted"),
    ("activity", "Activity"),
    ("reviewers", "Reviewer(s)"),
    ("url", "Document WS URL"),
    ("notes", "Notes"),
)

SHORT_NOTES = (
    ("Live capture failed: Stopped by user", "Stopped"),
    ("Live capture failed: Document deleted", "Document deleted on xCCB"),
    ("Live capture failed: Document not found", "Document not found on xCCB"),
    ("Live capture failed: Windows authentication/access failed", "Auth failed (401/403)"),
    ("Live capture failed", "Capture failed"),
    ("Invalid xCCB", "Invalid link"),
    ("Missing or ambiguous DocumentID", "Invalid link"),
    ("Actions scope", "Scope not confirmed"),
    ("Assigned by name list", "No listed names"),
    ("Actions completeness", "Actions not verified complete"),
    ("All document Actions", "No listed assigner"),
)


def short_note(reasons):
    parts = (reasons or "").split("; ")
    # Earlier SHORT_NOTES entries are root causes, so they win over generic follow-on reasons.
    for prefix, note in SHORT_NOTES:
        if any(part.startswith(prefix) for part in parts):
            return note
    first = parts[0]
    return first if len(first) <= 40 else first[:39] + "…"


def document_row(
    result,
    document,
    title,
    manager,
    phase,
    submitted,
    url,
    matches,
    reasons,
    organization="Unresolved",
    activity=None,
    reviewers=None,
):
    if isinstance(submitted, (date, datetime)):
        submitted = submitted.strftime("%Y-%m-%d")
    result = result or ""
    notes = (
        f"Assigned by: {matches}" if result == "No" and matches else short_note(reasons)
    )
    return tuple(
        "" if v is None else str(v) if index == 4 else " ".join(str(v).split())
        for index, v in enumerate((
            result,
            document,
            manager,
            organization,
            phase,
            title,
            submitted,
            activity,
            reviewers,
            url,
            notes,
        ))
    )


def read_report(path, *, read_only=False):
    """Return (status, groups, documents, summary_rows) from a generated report."""
    book = (
        load_workbook(path, read_only=True, data_only=False)
        if read_only
        else load_workbook(path)
    )
    try:
        summary_rows = list(book["Summary"].iter_rows(min_row=2, values_only=True))
        status = summary_rows[0][1] if summary_rows else None
        groups = list(
            book["By Author Manager"].iter_rows(min_row=2, values_only=True)
        )
        # Audit and result rows are written in the same order, so qualified audit rows align 1:1.
        audit = [
            row
            for row in book["Audit"].iter_rows(min_row=2, values_only=True)
            if len(row) > 7 and row[3] == "Qualified"
        ]
        rows_iter = book["Flawless submissions"].iter_rows(values_only=read_only)
        header = next(rows_iter, ())
        index = {
            (cell if read_only else cell.value): position
            for position, cell in enumerate(header)
        }
        activity_column = activity_header(index)
        documents = []
        for cells, checked in zip(rows_iter, audit):
            values = cells if read_only else tuple(cell.value for cell in cells)
            get = (
                lambda name: values[index[name]]
                if name in index and index[name] < len(values)
                else None
            )
            if read_only:
                url = checked[2] or ""
            else:
                link = cells[index["Document WS URL"]]
                url = (
                    link.hyperlink.target
                    if link.hyperlink and link.hyperlink.target
                    else (checked[2] or "")
                )
            documents.append(
                document_row(
                    checked[5],
                    checked[1],
                    get("Document") if "Document" in index else get("CCB Title"),
                    get("Author Manager"),
                    get("Phase"),
                    get("Document Submitted"),
                    url,
                    checked[6],
                    checked[7],
                    get("Organization"),
                    get(activity_column),
                    get("Reviewer(s)"),
                )
            )
        return status, groups, documents, summary_rows
    finally:
        book.close()


def read_results(path):
    """Return summary status, manager groups and per-submission rows from a generated report."""
    status, groups, documents, _ = read_report(path)
    return status, groups, documents
