from collections import OrderedDict
from datetime import datetime
from pathlib import Path
from statistics import mean
from typing import TypedDict, Dict, List, Set

from docx import Document

from audit_generator.exporter.accessibility_statement import (
    generate_docx_accessibility_statement,
    generate_html_accessibility_statement,
)
from audit_generator.exporter.report import generate_docx_report

CriteriaState = TypedDict(
    "CriteriaState",
    {
        "topic": str,
        "criteria": str,
        "criteria_name": str,
        "page": str,
        "status": str,
        "how_to_fix": str,
        "comments": str,
        "difficulty": str,
        "priority": str,
    },
)
AuditPage = TypedDict(
    "AuditPage",
    {
        "number": int,
        "name": str,
        "url": str,
        "significant_elements": str,
        "compliance": float,
    },
)
AuditResults = TypedDict(
    "AuditResults", {"compliance": float, "mean_compliance": float}
)
AuditErrors = Dict[str, Dict[str, List[CriteriaState]]]

# FIXME Ajouter les transverses comme des anomalies isolées, *même si les transverses sont propagées


class Audit:
    def __init__(self):
        self.rgaa_version = "4.1.2"

        self.entity_name = ""

        self.website_name = ""
        self.website_url = ""

        self.website_context = []

        """Intégré sous la forme « Contacter <website_contact_info> »."""
        self.website_contact_info = ""
        self.website_contact_url = ""

        self.website_tech = ["HTML 5", "CSS", "JavaScript"]

        self.date = datetime.now()

        self.auditor = ""
        self.auditor_company = ""

        self.pages: Dict[str, AuditPage] = OrderedDict()
        self.transverses: List[str] = []
        self.errors: AuditErrors = OrderedDict()

        self.freetext_non_compliances: Set[str] = set()
        self.exemptions_for_disproportionate_burden: Set[str] = set()
        self.exclusions: Set[str] = set()

        self.applicable_criteria: Set[str] = set()
        self.failed_criteria: Set[str] = set()

        self.audit_tools = [
            "Inspecteur de code de Mozilla Firefox",
            "Extension Web Developer",
            "Extension Stylus",
            "Extension HeadingsMap",
            "Tanaguru Webext",
            "Axe DevTools",
            "Color Contrast Analyser",
            "Extension HeadingsMap",
        ]

        self.audit_test_environment = [
            "VoiceOver",
            "Mozilla Firefox Developer Edition 127.0b8",
            "macOS Sonoma 14.5",
        ]

    def reorder(self):
        """
        Reorders errors to list them ordered by topic then criteria.
        """
        errors = OrderedDict(sorted(self.errors.items(), key=lambda t: t[0]))
        for topic in errors.keys():
            errors[topic] = OrderedDict(
                sorted(
                    errors[topic].items(),
                    key=lambda t: "{:02d}".format(int(t[0].split(".")[1])),
                )
            )
        self.errors = errors

    def errors_to_markdown(self) -> str:
        md = ""

        for topic, topic_errors in self.errors.items():
            md += f"### {topic}\n\n"
            for criteria, criteria_errors in topic_errors.items():
                md += f"#### {criteria_errors[0]['criteria']} – {criteria_errors[0]['criteria_name']}\n\n"
                for error in criteria_errors:
                    md += f"##### {error['page']}\n"
                    md += f"Difficulté : {error['difficulty']} — Priorité : {error['priority']}\n\n"
                    md += f"{error['how_to_fix']}\n"
                    if error["comments"]:
                        comment = f"\n_{error['comments']}_\n"
                        comment = comment.replace("\n\n", "_\n\n_")
                        md += comment
                    md += "\n"
                md += "\n"
            md += "\n"

        return md

    def generate_all_files(self, output_directory: Path) -> Path:
        file_prefix = f"{self.date:%Y-%m-%d} - {self.website_name} - "

        output_directory.mkdir(exist_ok=True)

        self.docx_accessibility_statement.save(
            output_directory / f"{file_prefix}Déclaration d’accessibilité.docx"
        )
        self.docx_report.save(output_directory / f"{file_prefix}Rapport d’audit.docx")

        with open(
            output_directory / f"{self.date:%Y-%m-%d}-déclaration-accessibilité.html",
            "w",
        ) as f:
            f.write(self.html_accessibility_statement)

    def print_report_summary(self):
        print(f"Critères applicables : {len(self.applicable_criteria)}")
        print(
            f"Critères validés     : {len(self.applicable_criteria) - len(self.failed_criteria)}"
        )
        print(f"Critères invalidés   : {len(self.failed_criteria)}")
        print()
        print(f"Conformité         : {self.compliance} %")
        print(f"Conformité         : {self.compliance_percentage} %")
        print(f"Conformité moyenne : {self.mean_compliance_percentage:0.000f} %")
        print()
        print(
            f"Conformité (si critiques corrigés) : {self.compliance_percentage_assuming_critical_fixed} %"
        )
        print(
            f"Conformité (si uniques corrigés)   : {self.compliance_percentage_assuming_once_in_all_fixed} %"
        )
        print(
            f"Conformité (si les deux corrigés)  : {self.compliance_percentage_assuming_once_in_all_and_critical_fixed} %"
        )

    """
    List of pages with at least a non-N/A criteria (i.e. pages to be considered for compliance).
    """

    @property
    def pages_with_applicable_criteria(self) -> List[AuditPage]:
        return [page for page in self.pages.values() if "compliance" in page]

    @property
    def compliance(self):
        return (len(self.applicable_criteria) - len(self.failed_criteria)) / len(
            self.applicable_criteria
        )

    @property
    def mean_compliance(self):
        return mean(
            [page["compliance"] for page in self.pages_with_applicable_criteria]
        )

    @property
    def compliance_percentage(self) -> int:
        return round(self.compliance * 100)

    @property
    def mean_compliance_percentage(self) -> int:
        return round(self.mean_compliance * 100)

    @property
    def compliance_assuming_critical_fixed(self) -> float:
        criteria_still_failed_if_critical_fixed = set(self.failed_criteria)
        for topic, topic_errors in self.errors.items():
            for criteria, criteria_errors in topic_errors.items():
                if all([error["priority"] == "Critique" for error in criteria_errors]):
                    criteria_still_failed_if_critical_fixed.remove(criteria)

        return (
            len(self.applicable_criteria) - len(criteria_still_failed_if_critical_fixed)
        ) / len(self.applicable_criteria)

    @property
    def compliance_percentage_assuming_critical_fixed(self) -> int:
        return int(self.compliance_assuming_critical_fixed * 100)

    @property
    def compliance_assuming_once_in_all_fixed(self) -> float:
        criteria_still_failed_if_once_in_all_fixed = set(self.failed_criteria)
        for topic, topic_errors in self.errors.items():
            for criteria, criteria_errors in topic_errors.items():
                if len(criteria_errors) == 1:
                    criteria_still_failed_if_once_in_all_fixed.remove(criteria)

        return (
            len(self.applicable_criteria)
            - len(criteria_still_failed_if_once_in_all_fixed)
        ) / len(self.applicable_criteria)

    @property
    def compliance_percentage_assuming_once_in_all_fixed(self) -> int:
        return int(self.compliance_assuming_once_in_all_fixed * 100)

    @property
    def compliance_assuming_once_in_all_and_critical_fixed(self) -> float:
        criteria_still_failed_if_these_fixed = set(self.failed_criteria)
        for topic, topic_errors in self.errors.items():
            for criteria, criteria_errors in topic_errors.items():
                if len(criteria_errors) == 1 or all(
                    [error["priority"] == "Critique" for error in criteria_errors]
                ):
                    criteria_still_failed_if_these_fixed.remove(criteria)

        return (
            len(self.applicable_criteria) - len(criteria_still_failed_if_these_fixed)
        ) / len(self.applicable_criteria)

    @property
    def compliance_percentage_assuming_once_in_all_and_critical_fixed(self) -> int:
        return int(self.compliance_assuming_once_in_all_and_critical_fixed * 100)

    @property
    def docx_report(self) -> Document:
        return generate_docx_report(self)

    @property
    def docx_accessibility_statement(self):
        return generate_docx_accessibility_statement(self)

    @property
    def html_accessibility_statement(self):
        return generate_html_accessibility_statement(self)

    @classmethod
    def generate_conformity_word(cls, compliance_percentage):
        if compliance_percentage < 50:
            return "non-conforme"
        elif compliance_percentage < 100:
            return "partiellement conforme"
        else:
            return "conforme"
