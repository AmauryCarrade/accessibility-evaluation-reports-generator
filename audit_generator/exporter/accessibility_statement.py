from __future__ import annotations
from typing import TYPE_CHECKING

from docx import Document
from jinja2 import Environment, PackageLoader, select_autoescape

from .docx_utils import add_hyperlink

if TYPE_CHECKING:
    from ..audit import Audit


def generate_html_accessibility_statement(audit: Audit) -> str:
    env = Environment(
        loader=PackageLoader("audit_generator", "templates"),
        autoescape=select_autoescape(),
    )

    template = env.get_template("accessibility_statement.jinja2")
    return template.render(audit=audit)


def generate_docx_accessibility_statement(audit: Audit) -> Document:
    doc = Document()

    doc.add_heading(f"Déclaration d’accessibilité — {audit.website_name}", 0)
    doc.add_paragraph(
        f"{audit.entity_name[0].upper()}{audit.entity_name[1:]} s’engage à rendre ses sites internet, intranet, "
        f"extranet et ses progiciels accessibles (et ses applications mobiles et mobilier urbain numérique) "
        f"conformément à l’article 47 de la loi n°2005-102 du 11 février 2005."
    )
    doc.add_paragraph(
        f"À cette fin, {audit.entity_name} met en œuvre la stratégie et les actions suivantes."
    )

    p = doc.add_paragraph(
        f"Schéma pluriannuel de mise en accessibilité 2024–2026", style="List Bullet"
    )
    p.add_run(" [METTRE LE LIEN OU RETIRER SI INEXISTANT]").bold = True

    p = doc.add_paragraph(f"Actions réalisées en 2022–2023", style="List Bullet")
    p.add_run(" [METTRE LE LIEN OU RETIRER SI INEXISTANT]").bold = True

    p = doc.add_paragraph(f"Plan d’actions 2024–2026", style="List Bullet")
    p.add_run(" [METTRE LE LIEN OU RETIRER SI INEXISTANT]").bold = True

    p = doc.add_paragraph("Cette déclaration d’accessibilité s’applique au site web ")
    add_hyperlink(p, audit.website_name, audit.website_url)
    p.add_run(" publié à l’adresse ")
    p.add_run(audit.website_url, style="Macro Text Char")
    p.add_run(".")

    # État de conformité

    doc.add_heading("État de conformité", 1)

    p = doc.add_paragraph(f"{audit.website_name} est ")
    if audit.compliance_percentage < 50:
        p.add_run(f"non-conforme").bold = True
    elif audit.compliance_percentage < 100:
        p.add_run(f"partiellement conforme").bold = True
    else:
        p.add_run("totalement conforme").bold = True
    p.add_run(
        f" avec le référentiel général d’amélioration de l’accessibilité (RGAA), version {audit.rgaa_version}, en "
        f"raison des non-conformités et des dérogations énumérées ci-dessous."
    )

    # Résultats des tests

    doc.add_paragraph()
    doc.add_heading("Résultat des tests", 2)

    doc.add_paragraph(
        f"L’audit de conformité réalisé par {audit.auditor_company} révèle que :"
    )

    p = doc.add_paragraph("", style="List Bullet")
    p.add_run(f"{audit.compliance_percentage} %").bold = True
    p.add_run(f" des critères du RGAA version {audit.rgaa_version} sont respectés ;")

    p = doc.add_paragraph(
        f"le taux moyen de conformité du site s’élève à {audit.mean_compliance_percentage} % ;",
        style="List Bullet",
    )
    p.add_run(" [FACULTATIF]").bold = True

    p = doc.add_paragraph(
        f"vous pouvez télécharger la grille d’audit détaillée.", style="List Bullet"
    )
    p.add_run(" [FACULTATIF ; METTRE LE LIEN OU RETIRER SI INEXISTANT]").bold = True

    # Contenus non-accessibles

    doc.add_paragraph()
    doc.add_heading("Contenus non-accessibles", 1)

    if audit.freetext_non_compliances:
        doc.add_heading("Non-conformités", 2)

        for p in audit.freetext_non_compliances:
            doc.add_paragraph(p, style="List Bullet")

    doc.add_paragraph()
    doc.add_heading("Dérogations pour charge disproportionnée", 2)
    if audit.exemptions_for_disproportionate_burden:
        for p in audit.exemptions_for_disproportionate_burden:
            doc.add_paragraph(p, style="List Bullet")
    else:
        doc.add_paragraph("Aucune.")

    if audit.exclusions:
        doc.add_paragraph()
        doc.add_heading("Contenus non soumis à l’obligation d’accessibilité", 2)

        for p in audit.exclusions:
            doc.add_paragraph(p, style="List Bullet")

    # Établissement de la déclaration

    doc.add_paragraph()
    doc.add_heading("Établissement de cette déclaration d’accessibilité", 1)

    doc.add_paragraph(
        f"Cette déclaration a été établie le {audit.date.strftime('%d/%m/%Y')}."
    )

    doc.add_paragraph()
    doc.add_heading("Technologies utilisées pour la réalisation du site", 2)
    for p in audit.website_tech:
        doc.add_paragraph(p, style="List Bullet")

    doc.add_paragraph()
    doc.add_heading("Environnement de test")
    doc.add_paragraph(
        "Les vérifications de restitution de contenus ont été réalisées sur la base de la combinaison fournie par la "
        "base de référence du RGAA, avec les versions suivantes."
    )

    for p in audit.audit_test_environment:
        doc.add_paragraph(p, style="List Bullet")

    doc.add_paragraph()
    doc.add_heading("Outils utilisés pour évaluer l’accessibilité", 2)
    for p in audit.audit_tools:
        doc.add_paragraph(p, style="List Bullet")

    doc.add_paragraph()
    doc.add_heading(
        "Pages du site ayant fait l’objet de la vérification de conformité", 2
    )
    for page in audit.pages.values():

        print(p, page["name"], page["url"])
        if page["url"]:
            p = doc.add_paragraph("", style="List Bullet")
            add_hyperlink(p, page["name"], page["url"])
        else:
            doc.add_paragraph(page["name"], style="List Bullet")

    # Retour d’information et contact

    doc.add_paragraph()
    doc.add_heading("Retour d’information et contact", 1)

    doc.add_paragraph(
        f"Si vous n’arrivez pas à accéder à un contenu ou à un service, vous pouvez contacter le responsable de "
        f"{audit.website_name} pour être orienté vers une alternative accessible ou obtenir le contenu sous "
        f"une autre forme."
    )

    if audit.website_contact_info or audit.website_contact_url:
        if audit.website_contact_url:
            p = doc.add_paragraph("", style="List Bullet")
            add_hyperlink(
                p,
                f"Envoyer un message à l’équipe de {audit.website_name}.",
                audit.website_contact_url,
            )
        if audit.website_contact_info:
            doc.add_paragraph(
                f"Contacter {audit.website_contact_info}", style="List Bullet"
            )

    # Recours

    doc.add_paragraph()
    doc.add_heading("Voies de recours", 1)

    doc.add_paragraph(
        "Si vous constatez un défaut d’accessibilité vous empêchant d’accéder à un contenu ou une fonctionnalité du "
        "site, que vous nous le signalez et que vous ne parvenez pas à obtenir une réponse de notre part, "
        "vous êtes en droit de faire parvenir vos doléances ou une demande de saisine au Défenseur des droits."
    )
    doc.add_paragraph("Plusieurs moyens sont à votre disposition.")
    p = doc.add_paragraph("Écrire un message au ", style="List Bullet")
    add_hyperlink(p, "Défenseur des Droits", "https://www.defenseurdesdroits.fr")
    p.add_run(".")
    doc.add_paragraph(
        "Contacter le délégué du Défenseur des droits dans votre région",
        style="List Bullet",
    )
    doc.add_paragraph(
        "Envoyer un courrier par la poste (gratuit, ne pas mettre de timbre).\n"
        "Défenseur des droits\n"
        "Libre réponse 71120\n"
        "75342 Paris CEDEX 07",
        style="List Bullet",
    )

    return doc
