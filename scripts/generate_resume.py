#!/usr/bin/env python3
"""Generate M Indra Kumar's professional Indian-format DevOps resume (.docx)."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn, nsmap
from docx.shared import Cm, Pt, RGBColor, Twips, Emu


NAVY = RGBColor(0x1B, 0x3A, 0x5F)
NAVY_HEX = "1B3A5F"
ACCENT = RGBColor(0x2E, 0x5A, 0x88)
BLACK = RGBColor(0x22, 0x22, 0x22)
GRAY = RGBColor(0x44, 0x44, 0x44)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RULE = "1B3A5F"

FONT = "Calibri"
FONT_NAME_FALLBACK = "Calibri"


def set_run_font(run, name=FONT, size=11, bold=False, italic=False, color=BLACK):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    # Avoid Word substituting theme colors
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:cs"), name)


def set_paragraph_spacing(p, before=0, after=0, line=240, exact=False):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = Pt(line / 20) if exact else None
    pPr = p._p.get_or_add_pPr()
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:before"), str(int(before * 20)))
    spacing.set(qn("w:after"), str(int(after * 20)))
    spacing.set(qn("w:line"), str(int(line)))
    spacing.set(qn("w:lineRule"), "exact" if exact else "auto")


def disable_widow_control(p):
    pPr = p._p.get_or_add_pPr()
    for tag in ("w:widowControl", "w:autoSpaceDE", "w:autoSpaceDN"):
        el = pPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            pPr.append(el)
        el.set(qn("w:val"), "0")


def set_run_no_spell(run):
    rPr = run._element.get_or_add_rPr()
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "en-IN")
    lang.set(qn("w:eastAsia"), "en-IN")
    rPr.append(lang)


def add_bottom_border(paragraph, color=RULE, sz="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_top_border(paragraph, color=RULE, sz="6"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), sz)
    top.set(qn("w:space"), "4")
    top.set(qn("w:color"), color)
    pBdr.append(top)
    pPr.append(pBdr)


def shade_paragraph(paragraph, fill=NAVY_HEX):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def set_cell_shading(cell, fill):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for name, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{name}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="FFFFFF", sz="0"):
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil" if sz == "0" else "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(borders)


def set_table_width(table, width_dxa):
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(width_dxa))
    tblW.set(qn("w:type"), "dxa")


def prevent_row_split(row):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    trPr.append(cant)


def add_text(p, text, **kwargs):
    run = p.add_run(text)
    set_run_font(run, **kwargs)
    set_run_no_spell(run)
    return run


def heading_bar(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=7, after=3, line=220)
    shade_paragraph(p, NAVY_HEX)
    # indent text slightly via left indent
    p.paragraph_format.left_indent = Cm(0)
    add_text(p, f"  {text.upper()}  ", name=FONT, size=10.5, bold=True, color=WHITE)
    disable_widow_control(p)
    return p


def body_para(doc, text, *, size=10.5, after=2, before=0, justify=True, italic=False, bold=False, color=BLACK):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if justify else WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=before, after=after, line=216)
    add_text(p, text, name=FONT, size=size, bold=bold, italic=italic, color=color)
    disable_widow_control(p)
    return p


def bullet(doc, text, *, size=10.5, after=1):
    p = doc.add_paragraph(style="List Bullet")
    p.clear()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=0, after=after, line=210)
    p.paragraph_format.left_indent = Cm(0.55)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    add_text(p, text, name=FONT, size=size, color=BLACK)
    disable_widow_control(p)
    # tighter bullet
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:left"), "280")
    ind.set(qn("w:hanging"), "160")
    return p


def two_col_line(doc, left, right, *, left_bold=True, size=11, before=2, after=0):
    """Job header: company/role left, dates right — using a borderless 2-col table."""
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)
    set_table_width(table, 10620)
    prevent_row_split(table.rows[0])

    left_cell, right_cell = table.rows[0].cells
    left_cell.width = Cm(12.2)
    right_cell.width = Cm(6.5)

    lp = left_cell.paragraphs[0]
    lp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(lp, before=before, after=after, line=220)
    add_text(lp, left, name=FONT, size=size, bold=left_bold, color=NAVY)

    rp = right_cell.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_paragraph_spacing(rp, before=before, after=after, line=220)
    add_text(rp, right, name=FONT, size=size - 0.5, bold=True, color=ACCENT)

    set_cell_margins(left_cell, top=20, bottom=0, left=0, right=40)
    set_cell_margins(right_cell, top=20, bottom=0, left=40, right=0)
    return table


def skill_table(doc, rows):
    table = doc.add_table(rows=len(rows), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table, color="D6DEE8", sz="4")
    set_table_width(table, 10620)

    for i, (label, value) in enumerate(rows):
        prevent_row_split(table.rows[i])
        c0, c1 = table.rows[i].cells
        c0.width = Cm(4.6)
        c1.width = Cm(14.1)
        fill = "EEF3F8" if i % 2 == 0 else "FFFFFF"
        set_cell_shading(c0, "E4ECF4")
        set_cell_shading(c1, fill)
        set_cell_margins(c0, top=18, bottom=18, left=60, right=50)
        set_cell_margins(c1, top=18, bottom=18, left=60, right=50)

        p0 = c0.paragraphs[0]
        set_paragraph_spacing(p0, before=0, after=0, line=210)
        add_text(p0, label, name=FONT, size=10, bold=True, color=NAVY)

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p1, before=0, after=0, line=210)
        add_text(p1, value, name=FONT, size=10, color=BLACK)
    return table


def configure_styles(doc):
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = BLACK
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    # Compact list bullet
    try:
        bullet_style = styles["List Bullet"]
        bullet_style.font.name = FONT
        bullet_style.font.size = Pt(10.5)
        pf = bullet_style.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(2)
    except KeyError:
        pass


def add_footer(doc):
    section = doc.sections[0]
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=0, line=200)
    add_top_border(p, color="1B3A5F", sz="6")
    add_text(p, "M Indra Kumar  |  DevOps Engineer  |  Page ", size=8, color=GRAY)
    # PAGE field
    run = p.add_run()
    fld_char_begin = OxmlElement("w:fldChar")
    fld_char_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_char_end = OxmlElement("w:fldChar")
    fld_char_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char_begin)
    run._r.append(instr)
    run._r.append(fld_char_end)
    set_run_font(run, size=8, color=GRAY)

    add_text(p, " of ", size=8, color=GRAY)
    run2 = p.add_run()
    fld_char_begin2 = OxmlElement("w:fldChar")
    fld_char_begin2.set(qn("w:fldCharType"), "begin")
    instr2 = OxmlElement("w:instrText")
    instr2.set(qn("xml:space"), "preserve")
    instr2.text = " NUMPAGES "
    fld_char_end2 = OxmlElement("w:fldChar")
    fld_char_end2.set(qn("w:fldCharType"), "end")
    run2._r.append(fld_char_begin2)
    run2._r.append(instr2)
    run2._r.append(fld_char_end2)
    set_run_font(run2, size=8, color=GRAY)


def build_document() -> Document:
    doc = Document()
    configure_styles(doc)

    section = doc.sections[0]
    section.page_width = Cm(21.0)  # A4
    section.page_height = Cm(29.7)
    section.left_margin = Cm(1.35)
    section.right_margin = Cm(1.35)
    section.top_margin = Cm(1.05)
    section.bottom_margin = Cm(1.15)
    section.header_distance = Cm(0.5)
    section.footer_distance = Cm(0.45)

    # ---- Name / contact header ----
    name = doc.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(name, before=0, after=0, line=280)
    add_text(name, "M INDRA KUMAR", name=FONT, size=18, bold=True, color=NAVY)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(title, before=1, after=3, line=220)
    add_text(title, "DevOps Engineer  |  AWS  •  Terraform  •  Kubernetes  •  CI/CD", name=FONT, size=11, bold=True, color=ACCENT)

    loc = doc.add_paragraph()
    loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(loc, before=0, after=2, line=210)
    add_text(loc, "Visakhapatnam, Andhra Pradesh, India", name=FONT, size=10, color=GRAY)

    contact = doc.add_paragraph()
    contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(contact, before=0, after=2, line=210)
    add_text(contact, "Mobile: +91 7671095380", size=10, color=BLACK)
    add_text(contact, "   |   ", size=10, color=GRAY)
    add_text(contact, "E-mail: mindrakumarindra@gmail.com", size=10, color=BLACK)
    add_bottom_border(contact, sz="18")

    links = doc.add_paragraph()
    links.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(links, before=2, after=2, line=210)
    add_text(links, "LinkedIn: linkedin.com/in/indra-kumar-m-806a821b9", size=10, color=BLACK)
    add_text(links, "   |   ", size=10, color=GRAY)
    add_text(links, "GitHub: github.com/indra380", size=10, color=BLACK)

    # ---- Career Objective (Indian format) ----
    heading_bar(doc, "Career Objective")
    body_para(
        doc,
        "To obtain a challenging DevOps Engineer position in a reputed organisation where I can apply "
        "3+ years of hands-on experience in AWS, Terraform, Linux & Windows Server administration, "
        "GitHub, Jenkins, GitHub Actions, Docker, Kubernetes, Argo CD, Helm, Grafana and Prometheus "
        "to design secure, scalable and automated production platforms.",
        size=10.5,
        after=4,
    )

    # ---- Professional Summary ----
    heading_bar(doc, "Professional Summary")
    summary_points = [
        "DevOps / Cloud / SRE engineer with 3+ years of experience (June 2023 – Present) delivering reliable AWS and hybrid platforms for production and non-production workloads.",
        "Hands-on in Terraform, Docker, Kubernetes, Helm, Argo CD, Jenkins, GitHub, GitHub Actions, Linux and Windows Server administration.",
        "Implements observability with Prometheus, Grafana and CloudWatch; delivered ~30% latency reduction via CloudFront and 15–20% cloud cost savings through right-sizing and schedule automation.",
        "Experienced in incident response, RCA, runbooks, IAM/RBAC security, secrets management and SLA-oriented production support.",
    ]
    for item in summary_points:
        bullet(doc, item)

    # ---- Technical Skills ----
    heading_bar(doc, "Technical Skills")
    skill_table(
        doc,
        [
            ("Cloud Platforms", "AWS (EC2, EKS, VPC, IAM, S3, RDS, CloudFront, Route 53, ALB/NLB, CloudWatch, KMS); Azure (VMs, AKS, Key Vault, Azure DevOps)"),
            ("Infrastructure as Code", "Terraform, CloudFormation, ARM Templates"),
            ("Operating Systems", "Linux (Ubuntu, Amazon Linux), Windows Server"),
            ("Version Control", "Git, GitHub"),
            ("CI / CD", "Jenkins, GitHub Actions, Azure DevOps, SonarQube"),
            ("Containers & GitOps", "Docker, Kubernetes (EKS/AKS), Helm, Argo CD, Amazon ECS"),
            ("Monitoring", "Prometheus, Grafana, CloudWatch, Azure Monitor"),
            ("Scripting & Config", "Python, Bash, PowerShell, Ansible"),
            ("Networking & Security", "DNS, VPC/Subnets, Load Balancers, SSL/TLS, IAM, RBAC, KMS, Azure Key Vault"),
        ],
    )

    # ---- Experience ----
    heading_bar(doc, "Professional Experience")
    two_col_line(
        doc,
        "Amzur, Visakhapatnam, Andhra Pradesh, India",
        "June 2023 – Present",
        size=11,
        before=6,
        after=0,
    )
    two_col_line(
        doc,
        "Junior Software Engineer – DevOps / Cloud / SRE",
        "3+ Years",
        left_bold=True,
        size=10.5,
        before=0,
        after=3,
    )

    experience = [
        "Designed, provisioned and operated AWS infrastructure using Terraform for VPC, EC2, EKS, IAM, S3, RDS, ALB/NLB, CloudFront and Route 53 across production and non-production environments.",
        "Administered Linux (Ubuntu, Amazon Linux) and Windows Server systems — user access, patching, Windows services, IIS/file-share operations and production troubleshooting.",
        "Built CI/CD pipelines in Jenkins and GitHub Actions for build/test, SonarQube quality gates, Docker image publish and controlled releases from GitHub repositories.",
        "Containerised applications with Docker and deployed on Kubernetes (EKS/AKS) using Helm, with GitOps continuous delivery through Argo CD.",
        "Implemented monitoring and alerting with Prometheus and Grafana (plus CloudWatch) for metrics, SLA tracking and faster incident response.",
        "Configured CloudFront CDN, SSL/TLS and Route 53 DNS, reducing end-user latency by approximately 30%; cut cloud cost 15–20% via right-sizing, auto-scaling and non-prod schedules.",
        "Enforced IAM least-privilege, Kubernetes RBAC, KMS / Azure Key Vault secrets management and vulnerability scanning of images and infrastructure.",
        "Handled incidents, RCA, runbooks, backups and DR preparedness; partnered with .NET, Angular and microservices teams and documented operational processes.",
    ]
    for item in experience:
        bullet(doc, item)

    # ---- Projects ----
    heading_bar(doc, "Key Projects")

    two_col_line(
        doc,
        "1. CRM Application (.NET & Angular) — AWS",
        "Role: DevOps Engineer",
        size=10.5,
        before=5,
        after=0,
    )
    body_para(
        doc,
        "Tech Stack: AWS (VPC, EC2, RDS, S3, IAM, CloudFront, Route 53, ALB), Terraform, Jenkins, GitHub, Ansible, CloudWatch, Linux & Windows Server",
        size=10,
        after=2,
        italic=True,
        color=GRAY,
        justify=False,
    )
    for item in [
        "Automated a multi-tier AWS environment with Terraform (networking, compute, storage, database) using reusable modules and environment-specific variables.",
        "Built Jenkins pipelines with GitHub and SonarQube; configured CloudFront/ALB HTTPS delivery and administered mixed Linux and Windows Server workloads for the .NET stack.",
    ]:
        bullet(doc, item)

    two_col_line(
        doc,
        "2. Scalable Interview Platform — Azure",
        "Role: DevOps Engineer",
        size=10.5,
        before=5,
        after=0,
    )
    body_para(
        doc,
        "Tech Stack: Azure (VNet, VMs, AKS, Key Vault, Azure Monitor), Terraform, Jenkins, GitHub Actions, Kubernetes, Helm, Linux",
        size=10,
        after=2,
        italic=True,
        color=GRAY,
        justify=False,
    )
    for item in [
        "Built a 3-tier Azure platform with Terraform and automated deployments through Jenkins and GitHub Actions.",
        "Deployed AKS workloads with Helm; applied Key Vault, RBAC and Azure Monitor dashboards/alerts for security and reliability.",
    ]:
        bullet(doc, item)

    two_col_line(
        doc,
        "3. EV Charging Network — AWS EKS Microservices",
        "Role: DevOps Engineer",
        size=10.5,
        before=5,
        after=0,
    )
    body_para(
        doc,
        "Tech Stack: AWS EKS, Docker, Kubernetes, Helm, Argo CD, Terraform, Jenkins, GitHub Actions, Prometheus, Grafana, CloudWatch",
        size=10,
        after=2,
        italic=True,
        color=GRAY,
        justify=False,
    )
    for item in [
        "Designed and deployed an EKS microservices platform with Terraform, Docker and Helm; implemented GitOps delivery using Argo CD with Jenkins / GitHub Actions CI.",
        "Established Prometheus and Grafana observability with CloudWatch for production readiness, autoscaling signals and SLA visibility.",
    ]:
        bullet(doc, item)

    # ---- Education ----
    heading_bar(doc, "Education")
    two_col_line(
        doc,
        "Bachelor of Technology — Electronics and Communication Engineering",
        "Year of Passing: 2023",
        size=10.5,
        before=5,
        after=0,
    )
    body_para(
        doc,
        "Koneru Lakshmaiah University (KL University), Vijayawada, Andhra Pradesh, India",
        size=10.5,
        after=3,
        justify=False,
    )

    # ---- Certifications & Achievements ----
    heading_bar(doc, "Certifications and Achievements")
    bullet(doc, "AWS Solutions Architect – Associate (Udemy) — 2024.")
    bullet(
        doc,
        "Star Performer | Certificate of Excellence — Amzur, 2024, awarded for outstanding performance and contribution.",
    )

    # ---- Declaration (classic Indian professional format) ----
    heading_bar(doc, "Declaration")
    body_para(
        doc,
        "I hereby declare that the information furnished above is true and correct to the best of my knowledge and belief.",
        size=10.5,
        after=6,
    )

    sign = doc.add_table(rows=2, cols=2)
    set_table_borders(sign)
    set_table_width(sign, 10620)
    prevent_row_split(sign.rows[0])
    prevent_row_split(sign.rows[1])
    sign.rows[0].cells[0].width = Cm(9.4)
    sign.rows[0].cells[1].width = Cm(9.3)
    sign.rows[1].cells[0].width = Cm(9.4)
    sign.rows[1].cells[1].width = Cm(9.3)

    p_place = sign.rows[0].cells[0].paragraphs[0]
    set_paragraph_spacing(p_place, before=2, after=0, line=220)
    add_text(p_place, "Place: Visakhapatnam", size=10.5, color=BLACK)

    p_sig = sign.rows[0].cells[1].paragraphs[0]
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_paragraph_spacing(p_sig, before=2, after=0, line=220)
    add_text(p_sig, "Yours faithfully,", size=10.5, italic=True, color=BLACK)

    p_date = sign.rows[1].cells[0].paragraphs[0]
    set_paragraph_spacing(p_date, before=2, after=0, line=220)
    add_text(p_date, "Date: 16 August 2026", size=10.5, color=BLACK)

    p_name = sign.rows[1].cells[1].paragraphs[0]
    p_name.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_paragraph_spacing(p_name, before=2, after=0, line=220)
    add_text(p_name, "(M. Indra Kumar)", size=10.5, bold=True, color=NAVY)

    for row in sign.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=20, bottom=20, left=0, right=0)

    add_footer(doc)
    return doc


def main():
    out_dir = Path(__file__).resolve().parents[1]
    docx_path = out_dir / "M_Indra_Kumar_DevOps_Resume.docx"
    doc = build_document()
    doc.save(docx_path)
    print(f"Wrote {docx_path}")


if __name__ == "__main__":
    main()
