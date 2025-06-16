from __future__ import annotations
from typing import TYPE_CHECKING

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from .docx_utils import add_hyperlink, set_cell_margins, add_page_number

if TYPE_CHECKING:
    from ..audit import Audit, CriteriaState

# TODO Ajouter une section “focus composants” (à remplissage manuel)

# TODO ajouter une simulation pour les corrections faciles (comme les isolées et les critiques)


def generate_docx_report(audit: Audit) -> Document:
    doc = Document()

    footer = doc.sections[0].footer
    footer.paragraphs[0].text = (
        f"Rapport d’audit — {audit.website_name} — {audit.auditor}\nRGAA {audit.rgaa_version}"
        f"\t\t"
    )
    add_page_number(footer.paragraphs[0])

    doc.add_heading(
        f"Rapport d’audit d’accessibilité — RGAA {audit.rgaa_version} — {audit.website_name}",
        0,
    )
    doc.add_paragraph(f"Réalisé pour {audit.entity_name}", style="Subtitle")

    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_paragraph()

    doc.add_paragraph(
        f"Cet audit a été réalisé par {audit.auditor} — {audit.auditor_company}"
    )

    doc.add_page_break()
    _generate_context_and_method(doc, audit)

    doc.add_page_break()
    _generate_accessibility_overview(doc, audit)

    doc.add_page_break()
    _generate_conclusions(doc, audit)

    doc.add_page_break()
    _generate_errors_summary(doc, audit)

    return doc


def _generate_context_and_method(doc: Document, audit: Audit) -> None:
    doc.add_heading("Introduction — Contexte et méthodologie", 1)
    doc.add_paragraph()

    doc.add_heading("Contexte", 2)
    doc.add_paragraph()

    for ctx in audit.website_context:
        doc.add_paragraph(ctx)

    doc.add_paragraph(
        f"La version utilisée pour réaliser les tests est la version {audit.rgaa_version} du RGAA (Référentiel "
        f"Général d’Amélioration de l’Accessibilité)."
    )
    p = doc.add_paragraph(
        f"Un audit RGAA est constitué de 13 thématiques, 106 critères et 257 tests, exécutés pour chacun des écrans "
        f"de l’échantillon du site. "
    )
    add_hyperlink(
        p,
        "La liste de ces critères est disponible en ligne.",
        "https://accessibilite.numerique.gouv.fr/methode/criteres-et-tests/",
    )

    doc.add_paragraph()
    doc.add_paragraph("Les technologies utilisées sur le site sont les suivantes.")
    for p in audit.website_tech:
        doc.add_paragraph(p, style="List Bullet")

    doc.add_paragraph()
    doc.add_paragraph(
        "Les outils suivants ont été utilisés pour vérifier l’accessibilité."
    )
    for p in audit.audit_tools:
        doc.add_paragraph(p, style="List Bullet")

    doc.add_paragraph()
    doc.add_paragraph(
        f"Les vérifications de restitution de contenus ont été réalisées sur la base de la combinaison fournie par la "
        f"base de référence du RGAA {audit.rgaa_version}, avec les versions suivantes."
    )
    for p in audit.audit_test_environment:
        doc.add_paragraph(p, style="List Bullet")

    doc.add_paragraph()
    doc.add_heading("Périmètre", 2)
    doc.add_paragraph()

    doc.add_paragraph(
        f"L’audit a porté sur un échantillon de {len(audit.pages.values())} pages."
    )

    table = doc.add_table(rows=1, cols=4, style="Colorful Grid Accent 1")

    table.autofit = False
    table.allow_autofit = False

    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "#"
    hdr_cells[1].text = "Nom"
    hdr_cells[2].text = "URL"
    hdr_cells[3].text = "Éléments significatifs"

    for page in audit.pages.values():
        row_cells = table.add_row().cells
        row_cells[0].text = str(page["number"])
        row_cells[1].text = page["name"]
        if page["url"]:
            add_hyperlink(row_cells[2].paragraphs[0], page["url"], page["url"])
        else:
            row_cells[2].text = ""
        row_cells[3].text = page["significant_elements"] or ""

    table.columns[0].width = Cm(0.9)
    table.columns[1].width = Cm(5)
    table.columns[2].width = Cm(4)
    table.columns[3].width = Cm(5)

    for row in table.rows:
        row.cells[0].width = Cm(0.9)
        row.cells[1].width = Cm(5)
        row.cells[2].width = Cm(4)
        row.cells[3].width = Cm(5)

    doc.add_paragraph()
    doc.add_paragraph(
        "Les éléments transverses (présents sur l’ensemble des pages de l’échantillon) considérés sont les suivants."
    )
    for p in audit.transverses:
        doc.add_paragraph(p, style="List Bullet")

    p = doc.add_paragraph("Une ")
    p.add_run("grille d’audit").bold = True
    p.add_run(
        " est annexée à ce rapport. Elle contient les résultats du contrôle de chaque page de l’échantillon au regard "
        "des critères de contrôle RGAA applicables."
    )

    doc.add_paragraph()
    doc.add_heading("Évaluation de la conformité", 2)
    doc.add_paragraph()

    doc.add_paragraph("Le RGAA attribut 3 niveaux de conformité.")

    p = doc.add_paragraph("", style="List Bullet")
    p.add_run("Conformité totale").bold = True
    p.add_run(" — Si tous les critères du référentiel ont été validés.")

    p = doc.add_paragraph("", style="List Bullet")
    p.add_run("Conformité partielle").bold = True
    p.add_run(" — Si au moins 50 % des critères du référentiel ont été validés.")

    p = doc.add_paragraph("", style="List Bullet")
    p.add_run("Non-conformité").bold = True
    p.add_run(
        "— Si moins de 50 % des critères du référentiel ont été validés, ou qu’aucun audit n’a été effectué, "
        "ou que l’audit n’est plus valide (s’il date de plus de trois ans ou si l’échantillon de l’audit n'est plus "
        "représentatif du site)."
    )

    p = doc.add_paragraph(
        "Le pourcentage de critères RGAA respectés s’obtient en divisant le nombre de critères validés sur "
    )
    p.add_run("l’ensemble des pages").italic = True
    p.add_run(" par le nombre de critères applicables.")

    p = doc.add_paragraph("", style="List Bullet")
    p.add_run("Critère validé").bold = True
    p.add_run(
        "— Un critère est validé s’il est validé sur toutes les pages de l’échantillon. Si un critère est invalidé "
        "sur une seule page de l’échantillon, il ne pourra pas être considéré comme valide pour le calcul du taux."
    )

    p = doc.add_paragraph("", style="List Bullet")
    p.add_run("Critère applicable").bold = True
    p.add_run(
        "— Pour qu’un critère soit applicable, il suffit qu’il le soit sur une seule page de l’échantillon. Ce qu’a "
        "pour corollaire qu’un critère est non applicable s’il est non applicable sur l’ensemble des pages de "
        "l’échantillon, sans exception."
    )

    doc.add_paragraph(
        "La déclaration d’accessibilité est valide à partir de sa date de publication. Elle doit être mise à jour :"
    )
    doc.add_paragraph(
        "à la date de modification substantielle ou de refonte du site concerné ;",
        style="List Bullet",
    )
    doc.add_paragraph(
        "3 ans après la date de publication de la déclaration ; ou,",
        style="List Bullet",
    )
    doc.add_paragraph(
        "18 mois au plus tard après la date de publication d’une nouvelle version du référentiel, pour les personnes "
        "qui appliquent la méthode technique.",
        style="List Bullet",
    )

    doc.add_paragraph(
        "Il peut cependant être souhaitable de mettre à jour plus régulièrement la déclaration d’accessibilité, "
        "y compris pour une même version de la méthode technique, afin de souligner les efforts réalisés et de mettre "
        "à jour le pourcentage de critères respectés."
    )


def _generate_accessibility_overview(doc: Document, audit: Audit) -> None:
    doc.add_heading(f"Accessibilité du site {audit.website_name}", 1)

    doc.add_heading("Niveau de conformité", 2)
    doc.add_paragraph()

    table = doc.add_table(rows=2, cols=4)
    for col in table.columns:
        col.width = Cm(4)
    hdr_cells = table.rows[0].cells
    hdr_cells[0].paragraphs[0].add_run("Critères applicables")
    hdr_cells[1].paragraphs[0].add_run("Critères validés")
    hdr_cells[2].paragraphs[0].add_run("Critères invalidés")
    hdr_cells[3].paragraphs[0].add_run("Taux de conformité")

    data_cells = table.rows[1].cells
    data_cells[0].paragraphs[0].add_run(f"{len(audit.applicable_criteria)}")
    data_cells[1].paragraphs[0].add_run(
        f"{len(audit.applicable_criteria) - len(audit.failed_criteria)}"
    )
    data_cells[2].paragraphs[0].add_run(f"{len(audit.failed_criteria)}")
    data_cells[3].paragraphs[0].add_run(f"{audit.compliance_percentage} %")

    for cell in hdr_cells:
        cell.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
        for par in cell.paragraphs:
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in par.runs:
                run.bold = True

    for cell in data_cells:
        cell.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for par in cell.paragraphs:
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in par.runs:
                run.bold = True
                run.font.size = Pt(24)

    doc.add_paragraph()
    p = doc.add_paragraph("Le taux de conformité globale de l’échantillon est de ")
    p.add_run(f"{audit.compliance_percentage} %").bold = True
    p.add_run(".")

    p = doc.add_paragraph("Le site ")
    p.add_run(audit.website_name).bold = True
    p.add_run(" est donc ")
    p.add_run(audit.generate_conformity_word(audit.compliance_percentage)).bold = True
    p.add_run(".")

    doc.add_paragraph()
    doc.add_heading("Niveau de conformité moyen par page", 2)
    doc.add_paragraph()

    doc.add_paragraph(
        f"Bien que cet indicateur n’ait aucune valeur légale, nous vous informons que le site a un taux de conformité "
        f"moyen par page de {audit.mean_compliance_percentage} %. Le taux pour chaque page est le suivant."
    )

    for page in audit.pages.values():
        doc.add_paragraph(
            f"{page["name"]} ({page["number"]}) — {int(page["compliance"] * 100) if "compliance" in page else "N/A"} %",
            style="List Bullet",
        )


def _generate_conclusions(doc: Document, audit: Audit) -> None:
    doc.add_heading("Conclusions", 1)
    doc.add_heading("Avis de l’auditeurice", 2)
    doc.add_paragraph().add_run(
        "[FIXME AUDITEURICE — PARTIE À MODIFIER POUR Y INSCRIRE LES CONCLUSIONS SELON LE MODÈLE CI-APRÈS]"
    ).bold = True

    doc.add_paragraph(
        "L’objectif principal du site est de [FIXME AUDITEURICE — COMPLÉTER]"
    )

    doc.add_paragraph("Les parcours utilisateur suivants ont été identifiés.")
    doc.add_paragraph("Page d’accueil (page 1)", style="List Bullet")
    doc.add_paragraph(
        "Recherche dans les contenus (transverses ; page 2, 6, 8)", style="List Bullet"
    )
    doc.add_paragraph(
        "[FIXME AUDITEURICE — CORRIGER ET COMPLÉTER AVEC TOUS LES PROCESSUS IDENTIFIÉS]",
        style="List Bullet",
    )

    doc.add_heading("Points saillants", 3)
    doc.add_paragraph()

    doc.add_paragraph(
        "[FIXME AUDITEURICE — INSÉRER ICI UN RÉSUMÉ VULGARISÉ ET SYNTHÉTIQUE DES PRINCIPAUX PROBLÈMES "
        "D’ACCESSIBILITÉ RENCONTRÉS]",
        style="List Bullet",
    )

    doc.add_paragraph(
        "Les non-conformités identifiées sur le site ont pour conséquence de provoquer des difficultés "
        "de navigation et de consultation pour les personnes :"
    )
    doc.add_paragraph(
        "[FIXME AUDITEURICE — COMPLÉTER ET AJUSTER EN FONCTION DES OBSERVATIONS CI-DESSUS]"
    )

    doc.add_paragraph(
        "utilisatrices de lecteurs d’écran (cécité, malvoyance, surdi-cécité) ;",
        style="List Bullet",
    )
    doc.add_paragraph("naviguant au clavier (handicaps moteur) ;", style="List Bullet")
    doc.add_paragraph("sourdes ou malentendantes ;", style="List Bullet")
    doc.add_paragraph("malvoyantes.", style="List Bullet")

    doc.add_paragraph()
    doc.add_heading("Priorisation des corrections", 2)

    doc.add_paragraph(
        "Important : cet audit porte sur un échantillon de pages (voir ci-dessus la section « Contexte "
        "et périmètre »). Pour être totalement conforme, il sera :"
    )
    p = doc.add_paragraph(style="List Bullet")
    p.add_run("obligatoire").bold = True
    p.add_run(
        " de corriger tous les éléments non-conformes identifiés dans l’échantillon ;"
    )
    p = doc.add_paragraph(style="List Bullet")
    p.add_run("nécessaire").bold = True
    p.add_run(
        " de procéder au respect des critères RGAA sur l’ensemble des pages du site."
    )

    doc.add_paragraph(
        "En effet, lors d’un audit de contrôle, des pages prises au hasard seront ajoutées au périmètre "
        "d’origine pour s’assurer que le service public a entrepris une démarche globale d’amélioration "
        "de l’accessibilité numérique."
    )

    doc.add_paragraph(
        "L’onglet « Récapitulatif » dans la grille d’audit (en annexe du rapport) présente la totalité "
        "des éléments non-conformes identifiés."
    )

    doc.add_paragraph(
        "Cela permettra aux équipes de classer les non-conformités par critères, niveaux de priorités ou "
        "niveaux de difficultés afin de planifier les actions de corrections et mise en conformité. Nous "
        "vous y indiquons quatre niveaux de priorité."
    )

    p = doc.add_paragraph(style="List Number")
    p.add_run("Critique (bloquant) — ").bold = True
    p.add_run(
        "Les utilisateurs ne peuvent pas atteindre, utiliser ou lire le contenu qui est "
    )
    p.add_run(
        "nécessaire pour utiliser la fonctionnalité principale de la page auditée"
    ).italic = True
    p.add_run(". Il n’y a pas d’alternative simple pour accéder au contenu.")

    p = doc.add_paragraph(style="List Number")
    p.add_run("Majeur — ").bold = True
    p.add_run("Les utilisateurs ne peuvent pas atteindre, utiliser ou lire le ")
    p.add_run("contenu informatif important").italic = True
    p.add_run(". Il n’y a pas d’alternative simple pour accéder au contenu.")

    p = doc.add_paragraph(style="List Number")
    p.add_run("Moyen — ").bold = True
    p.add_run("Les utilisateurs ne peuvent pas atteindre, utiliser ou lire le ")
    p.add_run("contenu informatif moins important").italic = True
    p.add_run(" lorsque le composant en non-conformité est ")
    p.add_run("transverse sur un ensemble de pages").italic = True
    p.add_run(". Il peut y avoir une alternative simple pour accéder au contenu.")

    p = doc.add_paragraph(style="List Number")
    p.add_run("Mineur — ").bold = True
    p.add_run("Les utilisateurs ne peuvent pas atteindre, utiliser ou lire le ")
    p.add_run("contenu informatif moins important").italic = True
    p.add_run(" lorsque le composant en non-conformité n’est ")
    p.add_run("pas transverse sur un ensemble de pages").italic = True
    p.add_run(". Il peut y avoir une alternative simple pour accéder au contenu.")

    doc.add_paragraph(
        "Nous vous y estimons également trois niveaux de difficulté technique. Gardez en mémoire que nous "
        "n'avons accès qu’à l’interface générée du site ; ainsi, ces niveaux de difficulté ne sont que "
        "des estimations et devront être confirmées par vos équipes techniques."
    )

    p = doc.add_paragraph(style="List Bullet")
    p.add_run("Basse — ").bold = True
    p.add_run(
        "La non-conformité peut être corrigée simplement en respectant le correctif proposé par l’auditeur ("
        "modification de la propriété ou de la valeur d’un élément par exemple). Il n’est pas nécessaire de "
        "modifier la structure de la page ou du composant."
    )

    p = doc.add_paragraph(style="List Bullet")
    p.add_run("Moyenne — ").bold = True
    p.add_run(
        "Il est nécessaire de modifier substantiellement le code de la page ou du composant (HTML, CSS, ARIA…)."
    )

    p = doc.add_paragraph(style="List Bullet")
    p.add_run("Forte — ").bold = True
    p.add_run(
        "Il sera probablement nécessaire de redesigner un ou plusieurs composants de la page, ou de modifier "
        "l’infrastructure ou le modèle de données sous-jacent au site."
    )

    doc.add_paragraph()
    doc.add_heading("Focus sur les non-conformités critiques", 2)

    doc.add_paragraph(
        "Ces éléments non-conformes constituent des éléments bloquants pour la navigation ou l’accès "
        "aux contenus essentiels. Consultez l’onglet « Récapitulatif » de la grille d’audit pour en "
        "obtenir une liste exhaustive."
    )

    __generate_fix_scenario(
        doc,
        audit,
        "l’ensemble des non-conformités critiques",
        audit.compliance_percentage_assuming_once_in_all_fixed,
    )

    for topic, topic_errors in audit.errors.items():
        for criteria, criteria_errors in topic_errors.items():
            for error in criteria_errors:
                if error["priority"] == "Critique":
                    doc.add_heading(f"{criteria} — {error["criteria_name"]}", 3)
                    doc.add_paragraph(
                        "[FIXME AUDITEURICE — PRÉCISER EN QUOI L'INVALIDATION DE CE CRITÈRE A UN IMPACT "
                        "SUR LES UTILISATEURICES]"
                    )
                    doc.add_paragraph()
                    break  # We only want to list criteria once.

    doc.add_heading("Focus sur les non-conformités isolées", 2)

    doc.add_paragraph(
        "On s’intéresse également aux critères qui ont été invalidés une seule fois sur l’échantillon. "
        "Cela permet d’identifier des éléments isolés. L’invalidation d’un critère sur une seule page "
        "de l’échantillon entraînant son invalidation sur l’ensemble du site, corriger ces éléments peut "
        "avoir un impact notable."
    )

    __generate_fix_scenario(
        doc,
        audit,
        "l’ensemble des non-conformités isolées",
        audit.compliance_percentage_assuming_once_in_all_fixed,
    )
    doc.add_paragraph()
    __generate_fix_scenario(
        doc,
        audit,
        "l’ensemble des non-conformités isolées ET des non-conformités critiques",
        audit.compliance_percentage_assuming_once_in_all_and_critical_fixed,
    )
    doc.add_paragraph()

    for topic, topic_errors in audit.errors.items():
        for criteria, criteria_errors in topic_errors.items():
            if len(criteria_errors) == 1:
                error = criteria_errors[0]
                doc.add_heading(f"{criteria} — {error["criteria_name"]}", 3)
                doc.add_paragraph(f"Sur la page {error["page"]}")
                __generate_page_fix_details(doc, error)

    doc.add_paragraph()
    doc.add_heading("Recommandations complémentaires", 2)
    doc.add_paragraph(
        "[FIXME AUDITEURICE — AJOUTER DES REMARQUES COMPLÉMENTAIRES OU SUPPRIMER LA SECTION]"
    )


def __generate_fix_scenario(
    doc: Document, audit: Audit, what_is_fixed: str, new_percentage: int
) -> None:
    if audit.compliance_percentage < new_percentage:
        improvement = new_percentage - audit.compliance_percentage

        table = doc.add_table(rows=1, cols=1, style="Table Grid")
        table.autofit = True
        cell = table.rows[0].cells[0]
        cell.width = Cm(20)
        set_cell_margins(cell, top=200, start=400, bottom=200, end=400)

        p = cell.paragraphs[0]
        p.add_run("Scénario — ")
        p.add_run(f"Pour une correction de {what_is_fixed}").bold = True
        p.add_run(", on obtient une ")
        p.add_run(
            f"amélioration de {improvement} point{"s" if improvement > 1 else ""} de pourcentage"
        ).bold = True
        p.add_run(
            f" de la note d’accessibilité du site (le taux de conformité évoluerait de {audit.compliance_percentage} "
            f"à {new_percentage} %)."
        )

        old_conformity = audit.generate_conformity_word(audit.compliance_percentage)
        new_conformity = audit.generate_conformity_word(new_percentage)
        if old_conformity != new_conformity:
            cell.add_paragraph()
            p = cell.add_paragraph()
            p.add_run(f"Le site {audit.website_name} deviendrait alors ")
            p.add_run(new_conformity).bold = True
            p.add_run(".")


def _generate_errors_summary(doc: Document, audit: Audit):
    doc.add_heading("Annexe — Synthèse des erreurs rencontrées", 1)
    doc.add_paragraph()

    for topic, topic_errors in audit.errors.items():
        doc.add_heading(topic, 2)

        for criteria, criteria_errors in topic_errors.items():
            if not criteria_errors:
                continue

            doc.add_heading(
                f"{criteria_errors[0]['criteria']} – {criteria_errors[0]['criteria_name']}",
                3,
            )
            doc.add_paragraph()

            for error in criteria_errors:
                doc.add_heading(error["page"], 4)
                __generate_page_fix_details(doc, error)


def __generate_page_fix_details(doc: Document, error: CriteriaState):
    doc.add_paragraph().add_run(
        f"Difficulté : {error['difficulty']} — Priorité : {error['priority']}"
    ).italic = True

    for fx in error["how_to_fix"].split("\n\n") if error["how_to_fix"] else []:
        doc.add_paragraph(fx)

    if not error["how_to_fix"]:
        print(
            f"[!] Aucune instruction de correction pour {error['page']} critère {error['criteria']} ({error['criteria_name']})"
        )
        doc.add_paragraph().add_run(
            "Aucune instruction de correction fournie."
        ).italic = True

    if error["comments"]:
        for comment in error["comments"].split("\n\n"):
            doc.add_paragraph().add_run(comment).italic = True

    doc.add_paragraph()
