from statistics import mean

from collections import OrderedDict

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from ..audit import Audit

_COLUMN_TOPIC = 1
_COLUMN_CRITERIA = 2
_COLUMN_CRITERIA_NAME = 3
_COLUMN_LEVEL = 4
_COLUMN_TESTS = 5
_COLUMN_METHOD = 6
_COLUMN_STATUS = 7
_COLUMN_E_ACCESSIBLE = 8
_COLUMN_DATE = 9
_COLUMN_HOW_TO_FIX = 10
_COLUMN_CODE_EXAMPLE = 11
_COLUMN_COMMENT = 12
_COLUMN_DEROGATION = 13
_COLUMN_TRANSVERSAL_ERROR = 14
_COLUMN_DIFFICULTY = 15
_COLUMN_PRIORITY = 16

_ORDERED_TOPICS = [
    "Images",
    "Cadres",
    "Couleurs",
    "Multimédia",
    "Tableaux",
    "Liens",
    "Scripts",
    "Éléments Obligatoires",
    "Structuration de l'information",
    "Présentation de l'information",
    "Formulaires",
    "Navigation",
    "Consultation",
]


def load_from_xlsx(wb: Workbook) -> Audit:
    """
    Loads audit data from Tanaguru’s XLSX file format.

    Data is loaded from project and individual page worksheets. You don’t need to generate summary to
    use this tool (but you do need to propagate transverses—this should be done at the beginning anyway).

    :param wb: The XLSX Tanaguru workbook.
    :return: The loaded audit data.
    """
    audit = Audit()

    # Looks for pages & transverses tables in the first page
    _extract_project_pages_and_transverses(wb["Projet"], audit)

    # For each page, extract errors and compliance statistics
    for sheet_name in wb.sheetnames:
        if sheet_name.startswith("Page") or sheet_name == "Transverse":
            _extract_audit_page(wb[sheet_name], sheet_name, audit)

    # Reorders errors to display them ordered by topic/criteria in reports
    audit.reorder()

    return audit


def _extract_project_pages_and_transverses(ws: Worksheet, audit: Audit) -> None:
    """
    Looks for pages & transverses tables in the first XLSX page.
    :param ws: The “Project” worksheet from Tanaguru’s XLSX file.
    :param audit: The audit, updated by reference.
    """
    _transverses_started = False
    _transverses_started_header_skipped = False

    for row in ws.iter_rows():
        if (
            row[0]
            and row[0].value
            and row[0].value.startswith("Page")
            and row[0].value != "Page"
        ):  # A page item line
            audit.pages[row[1].value] = {
                "number": int(row[0].value.replace("Page", "").strip()),
                "name": row[1].value,
                "url": row[2].value,
                "significant_elements": row[3].value,
            }

        # When we hit the “transverses” header, every first cell with text under it until cells are not empty are
        # transverses elements.
        if _transverses_started:
            first_cell = (
                row[0].value or row[1].value or row[2].value or row[3].value
            )  # will never be after the 4th col

            if _transverses_started_header_skipped and first_cell:
                audit.transverses.append(first_cell)

            if (
                not _transverses_started_header_skipped
                and first_cell
                and first_cell == "Nom"
            ):
                _transverses_started_header_skipped = True

        if _transverses_started and not _transverses_started_header_skipped:
            _transverses_started_header_skipped = True

        if (
            row[0].value or row[1].value or row[2].value or row[3].value
        ) == "Éléments Transverses":
            _transverses_started = True


def _extract_audit_page(ws: Worksheet, ws_name: str, audit: Audit) -> None:
    """
    Extracts errors and compliance statistics for a given page, and updates seen criteria.
    :param ws: The page’s worksheet from Tanaguru’s XLSX file.
    :param ws_name: The page name (must be the same as from the “Project” worksheet—if Tanaguru’s macros were used,
                    you’re fine here).
    :param audit: The audit, updated by reference.
    """
    page_name = ws["A1"].value or "Unknown"

    criteria_applicable = 0
    criteria_compilant = 0

    audit_page = audit.pages[page_name] if page_name in audit.pages else None

    _audit_page_grid_content_started = False

    for row in ws.iter_rows(max_row=106 + 3):
        if row[_COLUMN_TOPIC].value == "Images":
            _audit_page_grid_content_started = True

        if not _audit_page_grid_content_started:
            continue

        criteria = row[_COLUMN_CRITERIA].value
        criteria_status = str(row[_COLUMN_STATUS].value).lower()

        highlights = ["3.3", "3.2", "7.1", "7.3", "8.7", "10.4", "10.7"]
        if criteria in highlights and row[_COLUMN_HOW_TO_FIX].value:
            print(page_name, criteria, criteria_status)
            if page_name == "Unknown":
                print(ws_name)

        # print(criteria, criteria_status)
        if criteria_status != "na":
            # print("    applicable")
            criteria_applicable += 1
            audit.applicable_criteria.add(criteria)

        if criteria_status == "validé":
            criteria_compilant += 1
        elif criteria_status == "invalidé":
            audit.failed_criteria.add(criteria)

        if criteria_status != "invalidé":
            continue

        topic_name = f"{(_ORDERED_TOPICS.index(row[_COLUMN_TOPIC].value) + 1):02d} – {row[_COLUMN_TOPIC].value}"

        errors_criteria = audit.errors.setdefault(topic_name, OrderedDict()).setdefault(
            row[_COLUMN_CRITERIA].value, []
        )
        transversal_error_only = (
            row[_COLUMN_TRANSVERSAL_ERROR].value is not None
            and row[_COLUMN_HOW_TO_FIX].value is None
        )

        if transversal_error_only:
            continue

        errors_criteria.append(
            {
                "topic": topic_name,
                "criteria": row[_COLUMN_CRITERIA].value,
                "criteria_name": row[_COLUMN_CRITERIA_NAME].value,
                "page": (
                    f"{page_name} ({ws_name})" if ws_name != "Transverse" else ws_name
                ),
                "status": criteria_status,
                "how_to_fix": row[_COLUMN_HOW_TO_FIX].value,
                "comments": row[_COLUMN_COMMENT].value,
                "difficulty": row[_COLUMN_DIFFICULTY].value,
                "priority": row[_COLUMN_PRIORITY].value,
            }
        )

    if audit_page and criteria_applicable > 0:
        audit_page["compliance"] = float(criteria_compilant) / float(
            criteria_applicable
        )
