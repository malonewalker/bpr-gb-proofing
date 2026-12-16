"""Interior page counts for PDFs with separate cover and spine pages."""

from statistics import median


def spine_page_number(geometry):
    """Return the PDF page number of a separate, narrow spine, if present."""
    if len(geometry) < 5:
        return None
    width = median(page["w"] for page in geometry)
    height = median(page["h"] for page in geometry)
    for number, page in ((1, geometry[0]), (len(geometry), geometry[-1])):
        if page["w"] < width / 4 and 0.9 * height <= page["h"] <= 1.1 * height:
            return number
    return None


def cover_page_numbers(page_count, spine_page):
    """Return the front and back cover PDF page numbers."""
    if not page_count:
        return None, None
    front = 2 if spine_page == 1 else 1
    back = page_count - 1 if spine_page == page_count else page_count
    return front, back


def interior_page_count(physical_pages, spine_pages):
    cover_pages = 4
    interior_pages = physical_pages - cover_pages - spine_pages
    return {
        "cover_pages": cover_pages,
        "spine_pages": spine_pages,
        "interior_pages": interior_pages,
        "divisible_by_8": interior_pages % 8 == 0,
    }
