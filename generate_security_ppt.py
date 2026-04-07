from datetime import date
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor


TODAY = date.today().strftime("%d/%m/%Y")
OUTPUT = "/home/zhengmikal/delivery/tech3/R-Type/Soutenance_Securite_Protocoles_2026.pptx"


TITLE_COLOR = RGBColor(19, 52, 89)
ACCENT_COLOR = RGBColor(0, 120, 96)
TEXT_COLOR = RGBColor(36, 36, 36)


def style_title(shape):
    tf = shape.text_frame
    p = tf.paragraphs[0]
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = TITLE_COLOR


def style_subtitle(shape):
    tf = shape.text_frame
    p = tf.paragraphs[0]
    p.font.size = Pt(18)
    p.font.color.rgb = ACCENT_COLOR


def add_title_slide(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    slide.placeholders[1].text = subtitle
    style_title(slide.shapes.title)
    style_subtitle(slide.placeholders[1])


def add_bullet_slide(prs, title, bullets):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    style_title(slide.shapes.title)

    body = slide.shapes.placeholders[1].text_frame
    body.clear()

    for i, item in enumerate(bullets):
        text, level = item if isinstance(item, tuple) else (item, 0)
        if i == 0:
            p = body.paragraphs[0]
        else:
            p = body.add_paragraph()
        p.text = text
        p.level = level
        p.font.size = Pt(20 if level == 0 else 16)
        p.font.color.rgb = TEXT_COLOR


def add_two_column_slide(prs, title, left_title, left_items, right_title, right_items):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = title
    style_title(slide.shapes.title)

    left_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.7), Inches(5.8), Inches(4.8))
    right_box = slide.shapes.add_textbox(Inches(6.6), Inches(1.7), Inches(5.8), Inches(4.8))

    ltf = left_box.text_frame
    ltf.word_wrap = True
    ltf.text = left_title
    lp = ltf.paragraphs[0]
    lp.font.size = Pt(22)
    lp.font.bold = True
    lp.font.color.rgb = ACCENT_COLOR

    for item in left_items:
        p = ltf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(17)
        p.font.color.rgb = TEXT_COLOR

    rtf = right_box.text_frame
    rtf.word_wrap = True
    rtf.text = right_title
    rp = rtf.paragraphs[0]
    rp.font.size = Pt(22)
    rp.font.bold = True
    rp.font.color.rgb = ACCENT_COLOR

    for item in right_items:
        p = rtf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(17)
        p.font.color.rgb = TEXT_COLOR


def add_timeline_slide(prs, title, items):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = title
    style_title(slide.shapes.title)

    top = Inches(1.8)
    for idx, (period, content) in enumerate(items):
        y = top + Inches(idx * 1.0)
        period_box = slide.shapes.add_textbox(Inches(0.8), y, Inches(2.3), Inches(0.6))
        tfp = period_box.text_frame
        tfp.text = period
        p = tfp.paragraphs[0]
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = ACCENT_COLOR

        detail_box = slide.shapes.add_textbox(Inches(3.0), y, Inches(9.8), Inches(0.8))
        tfd = detail_box.text_frame
        tfd.text = content
        pd = tfd.paragraphs[0]
        pd.font.size = Pt(16)
        pd.font.color.rgb = TEXT_COLOR


def main():
    prs = Presentation()

    add_title_slide(
        prs,
        "Soutenance: Revue Continue des Protocoles et Failles",
        "Actualite securite informatique, standards eleves et adoption des nouveaux usages"
    )

    add_bullet_slide(
        prs,
        "Contexte et objectif",
        [
            "Reviser regulierement les protocoles existants face aux nouvelles failles.",
            "Maintenir un haut niveau de standards technologiques dans l'entreprise.",
            "Impulser une application concrete et recurrente des nouveaux outils securite.",
            "Demonstration: veille active + decisions techniques mesurables."
        ]
    )

    add_bullet_slide(
        prs,
        "Perimetre benchmarke (projet de reference)",
        [
            "Protocoles reseau: TCP, UDP, TLS, DNS, HTTP/2 (interfaces API et services).",
            "Composants C/C++ critiques: bibliotheques reseau, crypto, parsing, compression.",
            "Infrastructure: CI/CD, gestion des dependances, signatures, scans SCA.",
            "Surface d'attaque: client, serveur, pipeline de build et supply chain."
        ]
    )

    add_bullet_slide(
        prs,
        "Methodologie de veille securite",
        [
            "Sources: CERT-FR, CISA KEV, NVD, advisories editeurs, MITRE ATT&CK.",
            "Frequence: revue hebdomadaire + comite risque mensuel.",
            "Priorisation: criticite CVSS, exploitabilite, exposition metier, detectabilite.",
            "Sortie: plan de correction versionne et trace dans le backlog securite."
        ]
    )

    add_bullet_slide(
        prs,
        "Etude recente de failles marquantes (2023-2026)",
        [
            "CVE-2024-3094 (XZ Utils): compromission de supply chain via paquet legitime.",
            "CVE-2024-6387 (OpenSSH regreSSHion): RCE pre-authentification sur configurations ciblees.",
            "CVE-2023-44487 (HTTP/2 Rapid Reset): DDoS massif par abus de gestion des flux.",
            "CVE-2023-4863 (libwebp): corruption memoire exploitee en chaine via contenu image.",
            "Enseignement commun: patching rapide, defense en profondeur et verification des dependances."
        ]
    )

    add_two_column_slide(
        prs,
        "Impact direct sur les technologies benchmarkees",
        "Risques principaux",
        [
            "Execution de code via composants natifs non corriges",
            "Denis de service sur protocoles exposes",
            "Compromission de la chaine de build",
            "Dette securite liee a l'obsolescence"],
        "Contre-mesures prioritaires",
        [
            "SBOM + scanning automatises en CI",
            "Politique de patching avec SLA (Critique < 72h)",
            "Segmentation reseau et limitation du blast radius",
            "Durcissement protocoles et configuration secure-by-default"]
    )

    add_timeline_slide(
        prs,
        "Cycle de revision des protocoles (proposition operationnelle)",
        [
            ("Hebdo", "Surveillance CVE actives, verification des dependances et alertes exploit public."),
            ("Mensuel", "Audit de configuration des protocoles + test de regression securite."),
            ("Trimestriel", "Re-benchmark technologique et decisions d'evolution d'architecture."),
            ("Semestriel", "Exercice de crise et revue complete des risques residuels.")
        ]
    )

    add_bullet_slide(
        prs,
        "Nouveaux usages et outils a generaliser",
        [
            "SAST/DAST integres au pipeline avec seuils bloquants.",
            "Analyse de composition logicielle (SCA) et gestion proactive des CVE.",
            "Secrets scanning, signature d'artefacts et provenance des builds.",
            "Runbooks incident, exercices blue team et culture de remontee rapide."
        ]
    )

    add_bullet_slide(
        prs,
        "Indicateurs de performance securite (KPI)",
        [
            "MTTD / MTTR des vulnerabilities critiques.",
            "Taux de patch sous SLA par criticite.",
            "Taux de conformite des configurations protocolaires.",
            "Nombre de dependances obsoletes et tendance mensuelle.",
            "Taux d'echec securite en CI avant mise en production."
        ]
    )

    add_bullet_slide(
        prs,
        "Demonstration de connaissance de l'actualite cyber",
        [
            "Lecture croisee des alertes nationales (CERT-FR) et internationales (CISA/NVD).",
            "Capacite a relier une faille publique a un risque concret projet/metier.",
            "Arbitrage entre remediation immediate, mitigation transitoire et refonte.",
            "Argumentation des choix techniques devant les equipes et la direction."
        ]
    )

    add_bullet_slide(
        prs,
        "Conclusion",
        [
            "La revision continue des protocoles est un levier de resilience operationnelle.",
            "Les failles recentes confirment que la vitesse de reaction est strategique.",
            "La maturite vient d'un rituel: veille, priorisation, correction, verification.",
            f"Document genere le {TODAY}."
        ]
    )

    prs.save(OUTPUT)


if __name__ == "__main__":
    main()
