"""Interior page counts for PDFs with separate cover and spine pages."""

from statistics import median


def has_spine_page(geometry):
    """Identify a separate, narrow spine page at the front or back of the PDF."""
    if len(geometry) < 5:
        return False
    width = median(page["w"] for page in geometry)
    height = median(page["h"] for page in geometry)
    return any(
        page["w"] < width / 4 and 0.9 * height <= page["h"] <= 1.1 * height
        for page in (geometry[0], geometry[-1])
    )


def interior_page_count(physical_pages, spine_pages):
    cover_pages = 4
    interior_pages = physical_pages - cover_pages - spine_pages
    return {
        "cover_pages": cover_pages,
        "spine_pages": spine_pages,
        "interior_pages": interior_pages,
        "divisible_by_8": interior_pages % 8 == 0,
    }
