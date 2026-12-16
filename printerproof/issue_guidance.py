"""Match report issue labels to the published BPR issue key."""

import re


BOOK_REFERENCE_ISSUES = {
    "Spine book name": "Book spine does not match expected name",
    "Front cover book name": "Front Cover does not match expected name",
    "Front cover book sub-header": "Front Cover Sub-header does not match expected name",
    "Back cover book name": "Back Cover does not match expected name",
    "Back cover QR Bitly": "Back Cover QR Code issue",
}

ISSUE_ALIASES = {
    "Phone Numbers Mismatch": "Phone Number Mismatch",
    "missing from PDF file": "Missing from PDF",
    "expected 'Verified Workers' Comp' in Verified Block": "Expected ‘Verified Workers Comp’",
    "License may be missing": "‘[Label]’ prints with no licence number",
    "License number is unusual for this book": "Licence class rare in this book",
    "License length is unusual for this book": "Licence length unusual for class",
    **{label: f"Published book reference mismatch: {name}" for name, label in BOOK_REFERENCE_ISSUES.items()},
}


def _issue_key(text):
    return " ".join(str(text).replace("‘", "'").replace("’", "'").casefold().split())


def guidance_from_workbook(workbook):
    rows = workbook["BPR"].values
    headers = [_issue_key(header) for header in next(rows, ())]
    required = ["issue key", "meaning", "action"]
    if not all(header in headers for header in required):
        raise ValueError("The published BPR tab must contain Issue Key, Meaning, and Action columns.")
    key_col, meaning_col, action_col = (headers.index(header) for header in required)
    guidance = {}
    for row in rows:
        if key_col >= len(row) or row[key_col] is None:
            continue
        key = _issue_key(row[key_col])
        if not key:
            continue
        meaning = row[meaning_col] if meaning_col < len(row) else None
        action = row[action_col] if action_col < len(row) else None
        entry = (str(meaning).strip() if meaning is not None else "",
                 str(action).strip() if action is not None else "")
        if key in guidance and guidance[key] != entry:
            raise ValueError(f"The published BPR tab has conflicting guidance for {row[key_col]!r}.")
        guidance[key] = entry

    for label, alias in ISSUE_ALIASES.items():
        label_key, alias_key = _issue_key(label), _issue_key(alias)
        if label_key in guidance:
            guidance.setdefault(alias_key, guidance[label_key])
        elif alias_key in guidance:
            guidance[label_key] = guidance[alias_key]
    return guidance


def add_issue_guidance(rows, guidance):
    """Append the guidance for exact labels, grouped notes, and labels with details."""
    labels = "|".join(re.escape(key) for key in sorted(guidance, key=len, reverse=True))
    # Match at the start of an issue, including each issue in a combined profile note.
    # A colon, dash, or parenthesis can introduce details specific to the finding.
    pattern = re.compile(
        rf"(?:^|;\s*)(?:\[(?:internal|compare)\]\s*)?({labels})(?=$|[;:]|\s+(?:[—–(]|--?\s))"
    )
    for row in rows:
        keys = dict.fromkeys(
            match.group(1)
            for line in str(row.get("Issue", "")).splitlines()
            for match in pattern.finditer(_issue_key(line))
        ) if guidance else {}
        matches = [guidance[key] for key in keys]
        yield {
            **row,
            "Meaning": "\n\n".join(meaning for meaning, _ in matches if meaning),
            "Action": "\n\n".join(action for _, action in matches if action),
        }
