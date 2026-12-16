"""Published BPR proofing guidance and spellcheck workbook."""

from io import BytesIO
from urllib.request import urlopen

from openpyxl import load_workbook


REFERENCE_URL = (
    "https://docs.google.com/spreadsheets/d/e/"
    "2PACX-1vTXUesHe4VwsbRfm_IKsYMXrD9fEjZzjzVKRGNyRj9bogOUvog8_hyGXrDUSAJC7a0Xio0g5KMgmyol/"
    "pub?output=xlsx"
)


def download_workbook():
    """Fetch a fresh copy of the published workbook."""
    with urlopen(REFERENCE_URL, timeout=30) as response:
        return load_workbook(BytesIO(response.read()), read_only=True, data_only=True)
