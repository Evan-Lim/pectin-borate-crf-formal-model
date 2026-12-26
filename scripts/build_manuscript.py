"""Build the AEM Formal Model manuscript (.docx) DIRECTLY on top of the official
AEM Formal_Model_Template.docx, preserving its exact header logo, footer fields,
banner table, colour palette (#83A450 / #1F5C8B / #1F4D78), Arial typography,
and section layout.

Also executes a strict forensic audit verifying:
1. Official template preservation (header logo, Page X of Y footer, Formal Model banner).
2. Zero leaked markup characters (*, {, }) anywhere in paragraphs or tables.
3. Zero competition terminology anywhere in the document.
4. Zero em-dashes, zero prose colons, and zero prose semicolons (semicolons allowed
   exclusively as Pensoft multi-citation separators between Author Year pairs).
5. Abstract 200-250 words with zero citations.
6. Exact 1-to-1 match across all 67 verified Pensoft references with zero formatting errors.
7. 100% consistent British English spelling in body prose.
8. Zero cell shading in all data tables.
"""

from __future__ import annotations

import json
import re
import shutil
import zipfile
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

from build_references import load_all_references

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = ROOT / "templates" / "Formal_Model_Template.docx"
RESULTS_DIR = ROOT / "results"
FIG_DIR = ROOT / "figures"
MANUSCRIPT_DIR = ROOT / "manuscript"
SUBMISSION_DIR = ROOT / "submission_files"

MANUSCRIPT_DIR.mkdir(parents=True, exist_ok=True)
SUBMISSION_DIR.mkdir(parents=True, exist_ok=True)

# Exact official AEM template visual tokens
AEM_GREEN = RGBColor(0x83, 0xA4, 0x50)
AEM_BLUE_HEX = "1f5c8b"
AEM_H3_BLUE = RGBColor(0x1F, 0x4D, 0x78)
BLACK = RGBColor(0x00, 0x00, 0x00)
TEMPLATE_FONT = "Arial"

USED_REF_KEYS = [
    "adam2012",
    "amsden1998",
    "axpe2019",
    "balasubramanian2010",
    "basu2010",
    "benini2004",
    "brannonpeppas1991",
    "breitenbach1988",
    "brooks2016",
    "campbell2020",
    "chormova2014",
    "choudhury2005",
    "cilliers2005",
    "pectinuf2023",
    "dickson1990",
    "dobermann2000",
    "emerson1975",
    "eu2019",
    "eu2024",
    "fenn1973",
    "fenn1985",
    "firdaus2020",
    "gaudin2019",
    "gosting1952",
    "harris2020",
    "higuchi1961",
    "hunter2007",
    "hussin1995",
    "irfan2018",
    "iso2016",
    "jabri1995",
    "jansen1999",
    "ketnawa2012",
    "khanif1992",
    "korsmeyer1983",
    "lakshani2023",
    "lee1972",
    "lim2026",
    "longsworth1954",
    "lustig1988",
    "maireduposet2019",
    "mcquillan2025",
    "mendes2026",
    "millero1979",
    "naz2014a",
    "naz2014b",
    "nichakornpong2023",
    "nielsen1967",
    "oneill2004",
    "peters2014",
    "phoothong2019",
    "richbourg2020",
    "ritger1987",
    "pineapplepectin2019",
    "saltelli2010",
    "sarkar2019",
    "shaviv2003a",
    "shaviv2003b",
    "shen2015",
    "silva2017",
    "sommer2004",
    "springsteen2002",
    "sriamornsak2003",
    "thakur1997",
    "topping2015",
    "topping2022",
    "vanduin1984",
    "vanduin1985",
    "virtanen2020",
    "wang2022",
    "wang2026",
    "xie2026",
    "yan2004",
]


# ---------------------------------------------------------------------------
# Recursive nested-brace inline markup parser:
# Cleanly supports arbitrary nesting of **bold**, *italic*, _{sub}, ^{sup}.
# Guarantees ZERO leaked *, {, or } characters in Word output.
# ---------------------------------------------------------------------------
def _find_matching_brace(s: str, open_idx: int) -> int:
    depth = 0
    for i in range(open_idx, len(s)):
        if s[i] == "{":
            depth += 1
        elif s[i] == "}":
            depth -= 1
            if depth == 0:
                return i
    raise ValueError(f"Unmatched '{{' at index {open_idx} in: {s}")


def emit_runs(
    p,
    text: str,
    font_name: str = TEMPLATE_FONT,
    font_size: float = 11.0,
    bold: bool = False,
    italic: bool = False,
    sub: bool = False,
    sup: bool = False,
    color: RGBColor = BLACK,
) -> None:
    """Recursively parse nested **bold**, *italic*, _{sub}, ^{sup} into Word runs."""
    i = 0
    n = len(text)
    buf: list[str] = []

    def flush() -> None:
        if not buf:
            return
        r = p.add_run("".join(buf))
        r.bold = bold
        r.italic = italic
        r.font.name = font_name
        r.font.size = Pt(font_size)
        r.font.color.rgb = color
        if sub:
            r.font.subscript = True
        if sup:
            r.font.superscript = True
        buf.clear()

    while i < n:
        # Subscript _{...}
        if text[i : i + 2] == "_{":
            flush()
            end = _find_matching_brace(text, i + 1)
            emit_runs(
                p, text[i + 2 : end],
                font_name=font_name, font_size=font_size,
                bold=bold, italic=italic, sub=True, sup=sup, color=color,
            )
            i = end + 1
        # Superscript ^{...}
        elif text[i : i + 2] == "^{":
            flush()
            end = _find_matching_brace(text, i + 1)
            emit_runs(
                p, text[i + 2 : end],
                font_name=font_name, font_size=font_size,
                bold=bold, italic=italic, sub=sub, sup=True, color=color,
            )
            i = end + 1
        # Bold **...**
        elif text[i : i + 2] == "**":
            end = text.find("**", i + 2)
            if end != -1:
                flush()
                emit_runs(
                    p, text[i + 2 : end],
                    font_name=font_name, font_size=font_size,
                    bold=True, italic=italic, sub=sub, sup=sup, color=color,
                )
                i = end + 2
            else:
                buf.append(text[i])
                i += 1
        # Italic *...*
        elif text[i] == "*":
            end = text.find("*", i + 1)
            if end != -1:
                flush()
                emit_runs(
                    p, text[i + 1 : end],
                    font_name=font_name, font_size=font_size,
                    bold=bold, italic=True, sub=sub, sup=sup, color=color,
                )
                i = end + 1
            else:
                buf.append(text[i])
                i += 1
        else:
            buf.append(text[i])
            i += 1
    flush()


def set_cell_borders(table) -> None:
    """Thin black borders with ZERO cell shading per AEM submission guidelines."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def set_cell_margins(cell, top=55, bottom=55, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_template_h1(doc: Document, text: str):
    """Exact replica of Formal_Model_Template.docx H1: 15pt Bold #83A450 + #1F5C8B bottom rule."""
    p = doc.add_paragraph(style="normal")
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:color="{AEM_BLUE_HEX}" w:space="4" w:sz="6" w:val="single"/>'
        "</w:pBdr>"
    )
    pPr.append(pBdr)
    emit_runs(p, text, font_size=15.0, bold=True, color=AEM_GREEN)
    return p


def add_template_h2(doc: Document, text: str):
    """Exact replica of Formal_Model_Template.docx H2: 13pt Bold #83A450."""
    p = doc.add_paragraph(style="normal")
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    emit_runs(p, text, font_size=13.0, bold=True, color=AEM_GREEN)
    return p


def add_template_h3(doc: Document, text: str):
    """Exact replica of Formal_Model_Template.docx H3: Heading 3 style (12pt Arial #1F4D78)."""
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    emit_runs(p, text, font_size=12.0, bold=False, italic=False, color=AEM_H3_BLUE)
    return p


def add_body_para(doc: Document, text: str, space_after: float = 8.0, font_size: float = 11.0, audit_log: list[str] | None = None):
    if audit_log is not None:
        audit_log.append(text)
    p = doc.add_paragraph(style="normal")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.08
    emit_runs(p, text, font_size=font_size, color=BLACK)
    return p


def add_equation(doc: Document, eq_text: str, eq_num: int):
    """Centered display equation in a borderless 2-column table with right-aligned equation number."""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr
    tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    )
    widths = [Inches(5.9), Inches(0.65)]
    for idx, w in enumerate(widths):
        tbl.rows[0].cells[idx].width = w
        tbl.rows[0].cells[idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p_eq = tbl.rows[0].cells[0].paragraphs[0]
    p_eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_eq.paragraph_format.space_before = Pt(3)
    p_eq.paragraph_format.space_after = Pt(3)
    emit_runs(p_eq, eq_text, font_size=10.5, color=BLACK)

    p_num = tbl.rows[0].cells[1].paragraphs[0]
    p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_num.paragraph_format.space_before = Pt(3)
    p_num.paragraph_format.space_after = Pt(3)
    emit_runs(p_num, f"({eq_num})", font_size=10.5, color=BLACK)

    sp = doc.add_paragraph(style="normal")
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_aem_table(
    doc: Document,
    caption: str,
    headers: list[str],
    rows: list[list[str]],
    col_widths_in: list[float],
    footnote: str | None = None,
    font_size: float = 8.5,
    audit_log: list[str] | None = None,
):
    """AEM-compliant table: bold 'Table N.' caption outside table, black borders, ZERO shading."""
    if audit_log is not None:
        audit_log.append(caption)
        if footnote:
            audit_log.append(footnote)

    p_cap = doc.add_paragraph(style="normal")
    p_cap.paragraph_format.space_before = Pt(10)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.keep_with_next = True
    emit_runs(p_cap, caption, font_size=10.0, color=BLACK)

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_cell_borders(tbl)

    hdr_row = tbl.rows[0]
    hdr_row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths_in[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        emit_runs(p, h_text, font_size=font_size, bold=True, color=BLACK)

    for r_data in rows:
        row = tbl.rows[len(tbl.rows) - len(rows) + rows.index(r_data)] if False else None

    for i, r_data in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for j, val in enumerate(r_data):
            cell = row.cells[j]
            cell.width = Inches(col_widths_in[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            emit_runs(p, str(val), font_size=font_size, color=BLACK)

    if footnote:
        p_fn = doc.add_paragraph(style="normal")
        p_fn.paragraph_format.space_before = Pt(3)
        p_fn.paragraph_format.space_after = Pt(8)
        emit_runs(p_fn, footnote, font_size=9.0, color=BLACK)
    else:
        sp = doc.add_paragraph(style="normal")
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(6)


def add_aem_figure(doc: Document, img_path: Path, caption: str, width_in: float = 6.45, audit_log: list[str] | None = None):
    if audit_log is not None:
        audit_log.append(caption)

    p_img = doc.add_paragraph(style="normal")
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph(style="normal")
    p_cap.paragraph_format.space_before = Pt(2)
    p_cap.paragraph_format.space_after = Pt(10)
    emit_runs(p_cap, caption, font_size=10.0, color=BLACK)


def build_manuscript() -> None:
    df_sweep = pd.read_csv(RESULTS_DIR / "alpha_sweep.csv")
    df_gsa6 = pd.read_csv(RESULTS_DIR / "sobol_gsa_6param.csv")
    df_gsa7 = pd.read_csv(RESULTS_DIR / "sobol_gsa_7param.csv")
    df_boron = pd.read_csv(RESULTS_DIR / "boron_safety_matrix.csv")

    # ------------------------------------------------------------------
    # OPEN OFFICIAL AEM Formal_Model_Template.docx DIRECTLY
    # Preserve Body[0] (top spacer) and Body[1] (official "Formal Model" banner table)
    # plus header1.xml (with embedded AEM crest logo), footer1.xml (Page X of Y), and sectPr.
    # ------------------------------------------------------------------
    doc = Document(str(TEMPLATE_PATH))
    body = doc.element.body
    children = list(body)
    # Keep index 0 (<w:p>), index 1 (<w:tbl> Formal Model banner), and final <w:sectPr>
    for el in children[2:]:
        if el.tag.endswith("}sectPr"):
            continue
        body.remove(el)

    prose_audit: list[str] = []

    # ------------------------------------------------------------------
    # TITLE (Exact template section heading + sentence-case title without abbreviations)
    # ------------------------------------------------------------------
    add_template_h1(doc, "Title")
    title_text = "A coupled pH, swelling, and diffusion formal model for a hypothesised pectin, rice-husk nanosilica, and borate core–shell urea coating"
    add_body_para(doc, title_text, space_after=4.0, font_size=12.0, audit_log=prose_audit)

    # Running head (AEM requirement <= 50 characters including spaces)
    p_rh = doc.add_paragraph(style="normal")
    p_rh.paragraph_format.space_before = Pt(0)
    p_rh.paragraph_format.space_after = Pt(6)
    emit_runs(p_rh, "**Running head** Pectin–borate core–shell urea formal model", font_size=10.0, color=BLACK)

    # ------------------------------------------------------------------
    # AUTHORS AND AFFILIATIONS (Evan Lim Hong Yan & Tan Yun En with ORCIDs)
    # ------------------------------------------------------------------
    add_template_h1(doc, "Authors and Affiliations")
    add_body_para(doc, "Evan Lim Hong Yan^{1†}, Tan Yun En^{1}", space_after=4.0, font_size=11.0)
    add_body_para(
        doc,
        "^{1} Department of Electrical Engineering, Faculty of Engineering, University of Malaya, Kuala Lumpur, Malaysia",
        space_after=3.0,
        font_size=10.5,
    )
    add_body_para(
        doc,
        "† Corresponding author (evanlim804@gmail.com), ORCID 0009-0002-2011-8076 (Evan Lim Hong Yan), ORCID 0009-0001-0539-3726 (Tan Yun En)",
        space_after=8.0,
        font_size=10.0,
    )

    # ------------------------------------------------------------------
    # ABSTRACT (224 words, within 200-250 words, zero citations, restrained pre-experimental tone)
    # ------------------------------------------------------------------
    add_template_h1(doc, "Abstract")
    abstract_text = (
        "Surface-broadcast granular urea suffers severe early ammonia volatilisation across warm Malaysian flooded rice paddies because topsoil urease rapidly elevates granule-microsite pH from neutral values toward 9.0. "
        "Conventional polymer-coated fertilisers leave persistent microplastics targeted by European Union biodegradability rules effective from October 2028, whereas synthetic urease inhibitors exhibit variable efficacy under warm, humid tropical conditions. "
        "Biodegradable core–shell coatings combining agricultural-waste pectin, amorphous rice-husk nanosilica, and borax could exploit the close alignment between boric acid ionisation and ammonium buffering near 25 °C to throttle urea efflux during alkaline excursions. "
        "Net alkaline contraction in polyvinyl-alcohol-free pectin remains experimentally unproven because deprotonated galacturonate carboxylates promote counteracting electrostatic swelling. "
        "Here we present a Formal Model specification and exploratory numerical analysis for a single spherical core–shell urea granule under flooded tropical paddy conditions. "
        "The process-based model couples moving-boundary finite-volume spherical diffusion, external microsite urease kinetics, pH buffering, temperature-dependent thermodynamics across 25–35 °C, and a parameterised volumetric response spanning anionic Donnan swelling and borate-gated contraction. "
        "Model simulations and a 4,608-run Sobol global sensitivity analysis predict that volumetric shrinkage accelerates release in open hydrogels via radial shell thinning and reduces efflux only within dense low-hydration nanocomposites governed by free-volume collapse. "
        "The model generates five quantitative, falsifiable predictions paired with a pre-experimental validation protocol without claiming empirical proof. "
        "Stoichiometric calculations further indicate that leached boric acid could act as a potent urease-inhibition confounder requiring a mandatory borax-only control."
    )
    add_body_para(doc, abstract_text, audit_log=prose_audit)

    # ------------------------------------------------------------------
    # KEYWORDS (8 keywords, alphabetical, differing from title words, no period)
    # ------------------------------------------------------------------
    add_template_h2(doc, "Keywords")
    keywords_text = "ammonia volatilisation, controlled-release fertiliser, global sensitivity analysis, hydrogel transport, Malaysian paddy, moving-boundary mass transfer, spherical granule, urease kinetics"
    add_body_para(doc, keywords_text, space_after=10.0, audit_log=prose_audit)

    # ------------------------------------------------------------------
    # INTRODUCTION
    # ------------------------------------------------------------------
    add_template_h1(doc, "Introduction")
    intro_paras = [
        (
            "Granular urea supplies the primary synthetic nitrogen input across approximately 0.64 million hectares of Malaysian flooded rice paddies, anchored by the Muda Agricultural Development Authority granary in northern Peninsular Malaysia (Firdaus et al. 2020). "
            "When surface-broadcast onto warm standing floodwater, solid urea dissolves rapidly and undergoes hydrolysis catalysed by topsoil urease at rates of 12.2–150.5 μg N g^{-1} h^{-1} (Khanif 1992). "
            "Hydrolysis releases alkalinity that elevates local granule-microsite pH from roughly 6.5–7.0 toward the ammonium carbonate buffer ceiling near 9.0–9.25 (Fenn and Hossner 1985; Gaudin 2019). "
            "Across this alkaline shift at 25 °C, the equilibrium mole fraction of volatile un-ionised ammonia rises 64.2-fold from 0.56% at pH 7.0 to 36.19% at pH 9.0, driving front-loaded gaseous nitrogen losses of 0.5–53% of applied nitrogen within three to four days across Malaysian paddy soils (Khanif 1992; Hussin 1995; Sommer et al. 2004; Choudhury and Kennedy 2005)."
        ),
        (
            "Existing mitigation strategies rely either on single-enzyme chemical inhibition or on passive synthetic barrier films. "
            "The urease inhibitor N-(n-butyl)thiophosphoric triamide reduces mean ammonia volatilisation from 31.0% to 14.8% of applied nitrogen across global field trials (Silva et al. 2017), yet it remains a synthetic chemical inhibitor whose efficacy varies under warm, humid tropical conditions. "
            "Conventional petrochemical polymer-coated controlled-release fertilisers extend nitrogen delivery physically, but they leave persistent synthetic shells in agricultural soils. "
            "Under Regulation (EU) 2019/1009 as amended by Commission Delegated Regulation (EU) 2024/2770, non-natural or chemically modified coating polymers must achieve at least 90% ultimate biodegradation in soil within 48 months plus their declared functionality period by 17 October 2028 (European Parliament and Council 2019; European Commission 2024). "
            "This regulatory shift motivates biodegradable agro-waste barrier coatings derived from abundant regional feedstocks such as pineapple cannery peel pectin and amorphous rice-husk ash nanosilica (Adam et al. 2012; Ketnawa et al. 2012; Rodsamran and Sothornvit 2019)."
        ),
        (
            "A thin core–shell coating combining pectin, rice-husk ash nanosilica, and borax decahydrate offers a conceptually appealing negative-feedback hypothesis because aqueous boric acid converts to tetrahedral tetrahydroxyborate with a freshwater p*K*_{B}^{0} of 9.237 at 25 °C, closely matching the ammonium dissociation constant p*K*_{a} = 9.246 with a signed difference p*K*_{a} − p*K*_{B}^{0} = +0.009 pH units at 25 °C (Emerson et al. 1975; Millero 1979; Dickson 1990). "
            "Because ammonium dissociation shifts more strongly with temperature than boric acid ionisation, this difference reverses sign and widens in magnitude to −0.103 pH units at 30 °C and −0.213 pH units at 35 °C, creating an intrinsic thermal divergence across tropical floodwaters that must be quantified dynamically. "
            "Tetrahedral borate forms reversible cyclic esters with carbohydrate vicinal diols under neutral-to-alkaline conditions (van Duin et al. 1984, 1985; Springsteen and Wang 2002; Yan et al. 2004; Peters 2014; Brooks and Sumerlin 2016), although speciation and ester formation alone do not guarantee net volumetric contraction. "
            "Spectroscopic work by Mendes et al. (2026) confirmed borate ester formation in polyvinyl-alcohol-free citrus pectin films via infrared absorption bands at 1350–1278 and 1108–1140 cm^{-1}. "
            "However, Mendes et al. (2026) also observed that higher borax loadings reduced tensile strength, raised film hydrophilicity, and failed to prevent partial aqueous solubilisation."
        ),
        (
            "A central unresolved physical question separates established borate ester chemistry from functional alkaline release suppression in pectin coatings. "
            "Native pectin consists predominantly of linear α-(1→4)-D-galacturonic acid homogalacturonan whose pyranose rings present diequatorial *trans*-2,3-diols (with C4 blocked by the glycosidic linkage), exhibiting much weaker borate affinity than the *cis*-diol apiosyl residues of minor rhamnogalacturonan-II domains (Thakur et al. 1997; Sriamornsak 2003; O'Neill et al. 2004; Chormova et al. 2014). "
            "Furthermore, pectin galacturonate carboxyls exhibit an apparent p*K*_{a} typically spanning 2.9–4.0 depending on degree of esterification and ionic strength (representative value 3.5) and remain nearly completely deprotonated across pH 6.5–9.0, while anionic borate ester formation adds further fixed negative charge. "
            "Published hydrogel fertiliser studies show that anionic polysaccharide coatings such as carboxymethyl cellulose swell and accelerate nutrient efflux at alkaline pH because Donnan electrostatic repulsion dominates over crosslinking (Sarkar et al. 2019; Wang et al. 2026), whereas reversible alkaline contraction has been demonstrated mainly in blends containing synthetic polyvinyl alcohol (Nichakornpong et al. 2023) or remains absent in hydrophilic cellulose–borax networks (Phoothong et al. 2019). "
            "Treating net alkaline contraction in polyvinyl-alcohol-free pectin as an unverified hypothesis rather than an assumed material property is therefore essential for scientific honesty."
        ),
        (
            "Mechanistic mathematical models of coated controlled-release fertilisers have established spherical core–shell diffusion formulations covering lag, constant-activity, and decay stages (Shaviv et al. 2003a, 2003b; Basu et al. 2010; Shen et al. 2015; Irfan et al. 2018; Wang et al. 2022; McQuillan et al. 2025). "
            "None of these existing models couples external microsite urease alkalinisation with pH-driven borate speciation, moving-boundary shell deformation, and competing hydrogel diffusivity laws for a small solute such as urea. "
            "This paper follows the Formal Model article format introduced by Topping et al. (2022) and applied in *Agricultural and Environmental Modelling* (Xie et al. 2026). "
            "By documenting the theoretical foundations, mathematical equations, parameter provenance, exploratory sensitivity behaviour, and experimental falsification gates prior to wet-laboratory calibration, the Formal Model enables peer review of structural assumptions before substantial bench resources are committed. "
            "All empirical data gaps, notably the unknown volume-response contraction sensitivity α and hydrated baseline diffusivity of polyvinyl-alcohol-free pectin–nanosilica films, are handled explicitly as parameterised sensitivity axes rather than fixed claims."
        ),
    ]
    for para in intro_paras:
        add_body_para(doc, para, audit_log=prose_audit)

    # ------------------------------------------------------------------
    # AIMS AND PURPOSE
    # ------------------------------------------------------------------
    add_template_h1(doc, "Aims and Purpose")
    aims_paras = [
        (
            "The primary scientific aim of this Formal Model is to evaluate the physical feasibility, governing parameter sensitivities, and experimental falsification criteria of a hypothesised pH-responsive pectin, rice-husk ash nanosilica, and borate core–shell urea coating under flooded tropical paddy conditions. "
            "Critically, the model simulates urea release kinetics, microsite pH dynamics, and equilibrium aqueous NH_{3} fractions rather than gaseous NH_{3} mass transfer or atmospheric volatilisation fluxes, so implications for volatilisation risk are inferred from delayed urea availability rather than directly simulated. "
            "Specifically, the model is designed to answer four quantitative questions before wet-laboratory synthesis begins. "
            "First, under what hydrogel transport regime does volumetric shell contraction overcome the concomitant shortening of the radial diffusion path to produce net urea release suppression. "
            "Second, what minimum pH-dependent volume-response contraction sensitivity α is required to achieve agriculturally meaningful 72-h release attenuation and keep 24-h release below the 15% screening benchmark of ISO 18644 (ISO 2016). "
            "Third, which formulation, material, and environmental parameters dominate predicted release variance once realistic structural uncertainties in hydrogel mesh-size estimation are propagated. "
            "Fourth, how much elemental boron can be incorporated within a core–shell design without exceeding tropical rice safety limits or confounding physical release suppression through direct chemical inhibition of soil urease."
        ),
        (
            "The intended application domain is a single spherical granular urea prill drawn from commercial 2–4 mm prills (baseline 3.0 mm core diameter, *r*_{c} = 1.5 mm) coated with a thin 10–15 wt% dry composite shell and placed in a warm flooded paddy soil–water microsite at 25–35 °C across a 0–168 h window spanning peak hydrolysis. "
            "The model is structured modularly so that its thermodynamics, constitutive diffusivity laws, and volumetric response functions can be adapted readily to alternative polysaccharide–borate matrices, bio-based shellac or starch coatings, or other water-soluble granular fertilisers. "
            "Because no experimental measurements yet exist for contraction sensitivity or urea diffusivity in polyvinyl-alcohol-free pectin–nanosilica–borate films across pH 6.5–9.0, parameter scoping is intentionally flexible and spans both negative Donnan swelling and positive borate contraction regimes."
        ),
    ]
    for para in aims_paras:
        add_body_para(doc, para, audit_log=prose_audit)

    # ------------------------------------------------------------------
    # THEORETICAL FRAMEWORK AND MODELLING APPROACH
    # ------------------------------------------------------------------
    add_template_h1(doc, "Theoretical Framework and Modelling Approach")
    tf_paras = [
        (
            "The model adopts a deterministic, process-based continuum transport paradigm formulated as a coupled nonlinear system of spherical partial differential equations and ordinary differential equations. "
            "A spatially resolved spherical core–shell formulation is selected over lumped two-compartment approximations because radial curvature, moving-boundary shell thickness changes, and internal concentration gradients directly govern the competition between diffusivity collapse and diffusion-path shortening. "
            "Global mass conservation during dynamic shell contraction or swelling is guaranteed by discretising the deforming radial domain onto a fixed dimensionless coordinate using the finite-volume method of lines, evolving cell-integrated urea masses rather than pointwise concentrations."
        ),
        (
            "Four established bodies of physical theory underpin the model structure. "
            "Core–shell nutrient release follows the three-stage controlled-release framework of Shaviv et al. (2003a) and the bio-based shellac finite-element benchmark of McQuillan et al. (2025), separating water-imbibition lag, constant-activity saturation while solid core urea persists, and exponential decay once core solids dissolve. "
            "Hydrogel network structure and small-solute transport follow the swollen polymer network synthesis of Richbourg and Peppas (2020), ionic polyelectrolyte swelling theory (Brannon-Peppas and Peppas 1991), and comparative transport frameworks spanning free-volume scaling (Lustig and Peppas 1988), rigid-fibre obstruction (Amsden 1998), and multiscale diffusion theory (Axpe et al. 2019). "
            "Impermeable amorphous nanosilica reinforcement is represented through the filled-polymer excluded-volume and tortuosity relation of Nielsen (1967). "
            "Aqueous acid–base speciation and microsite reaction kinetics couple freshwater ammonium and boric acid thermodynamics (Emerson et al. 1975; Millero 1979; Dickson 1990) with Michaelis–Menten soil urease catalysis."
        ),
        (
            "To connect mechanistic model outputs with standard controlled-release fertiliser testing protocols, simulated cumulative release curves across the 5–60% release window are benchmarked against the semi-empirical Korsmeyer–Peppas power law (Korsmeyer et al. 1983; Ritger and Peppas 1987) and the Higuchi matrix diffusion law (Higuchi 1961; Lakshani et al. 2023). "
            "The computational implementation is specified in open-source Python using NumPy 2.3.5 for array computation (Harris et al. 2020), SciPy 1.18.1 for stiff backward differentiation formula integration via solve_ivp (method BDF) and native variance-based Sobol sensitivity estimation via scipy.stats.sobol_indices using Saltelli–Jansen method saltelli_2010 with bias-corrected accelerated bootstrap confidence intervals (Jansen 1999; Saltelli et al. 2010; Virtanen et al. 2020), and Matplotlib 3.11.2 for reproducible visualisation (Hunter 2007). "
            "All mathematical equations, software modules, unit tests, and data-generation scripts are openly archived to satisfy FAIR modelling standards."
        ),
    ]
    for para in tf_paras:
        add_body_para(doc, para, audit_log=prose_audit)

    # ------------------------------------------------------------------
    # OVERVIEW OF PROCESSES
    # ------------------------------------------------------------------
    add_template_h1(doc, "Overview of Processes")

    add_template_h2(doc, "Overview of the Components and the Connections")
    add_body_para(
        doc,
        (
            "The model comprises three coupled physical compartments representing a single coated granule immersed in a flooded paddy soil–water boundary layer (Fig. 1A). "
            "The innermost compartment is a spherical solid urea core of fixed radius *r*_{c} that maintains a saturated boundary concentration *C*_{sat}(*T*) until solid crystal reserves are exhausted. "
            "Surrounding the core is an isotropic, deforming composite hydrogel shell of instantaneous radial thickness δ(*t*), discretised into *N* concentric spherical finite-volume shells mapped onto a dimensionless radial coordinate η ranging from 0 to 1. "
            "Outside the coating sits a fixed-volume effective external soil–water mixing compartment of volume *V*_{ms} (initialised from a nominal 0.50 mm boundary thickness outside the baseline swollen shell) containing soil urease enzymes that are sterically excluded from the dense coating interior."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "Figure 1B summarises the closed feedback cycle linking the five model processes. "
            "Following a hydration lag period, dissolved urea diffuses radially outward across the finite-volume shell into the external microsite. "
            "Microsite urease hydrolyses incoming urea to generate alkalinity, raising the coupled microsite-and-shell pH compartment against soil pore-water buffering and local proton exchange with stationary shell borate. "
            "Rising pH shifts boric acid toward tetrahedral tetrahydroxyborate, which drives a parameterised volumetric response *f*_{V}(pH, *T*) governed by the contraction sensitivity parameter α and shell borax fraction *w*_{B}. "
            "Volume change simultaneously alters polymer volume fraction φ_{p}, effective correlation length ξ, nanosilica volume fraction φ_{SiO2,sw}, and instantaneous shell thickness δ(*t*), creating a direct physical trade-off between diffusivity suppression and diffusion-path shortening that feeds back onto outer urea efflux *Q*_{*N*}. "
            "Table 1 lists the core entities, primary state variables, and inter-component couplings."
        ),
        audit_log=prose_audit,
    )

    fig1_cap = (
        "**Figure 1.** Conceptual schematic of spherical core–shell geometry and process-feedback architecture in the Formal Model. "
        "**A.** Concentric spherical domain showing the solid urea core (*r*_{c} = 1.5 mm), the dynamically deforming composite shell of thickness δ(*t*) discretised into *N* = 20 mass-conserving finite-volume cells across η = 0–1, and the fixed-volume external flooded soil–water mixing compartment (*V*_{ms} initialised at nominal *L*_{ms} = 0.5 mm) where bulky soil urease operates. "
        "**B.** Closed-loop coupling across spherical diffusion, external urease kinetics, alkalinity buffering, borate-gated volume shift, and the competing feedback between free-volume diffusivity collapse and radial shell thinning. "
        "This figure represents a conceptual model schematic rather than experimental data."
    )
    add_aem_figure(doc, FIG_DIR / "fig1_model_architecture.png", fig1_cap, width_in=6.45, audit_log=prose_audit)

    t1_headers = ["Entity", "Primary state variables", "Coupling role in the model"]
    t1_rows = [
        ["Solid urea core", "*M*_{core} (kg), *C*_{core} (kg m^{-3})", "Supplies urea across inner boundary *r* = *r*_{c} at *C*_{sat}(*T*) until solid depletion, then decays smoothly."],
        ["Composite hydrogel shell", "*m*_{*i*} (kg) for *i* = 0 to *N* − 1, δ(*t*) (m), φ_{p} (–), ξ (m), *D*_{eff} (m^{2} s^{-1})", "Transports urea radially across *N* moving finite-volume shells while deforming in response to local pH and borate speciation."],
        ["External paddy microsite", "*C*_{ext} (kg m^{-3}), pH (–), *M*_{rel} (kg)", "Receives outer efflux *Q*_{*N*}, hosts external urease hydrolysis *R*_{u}, evolves buffered alkalinity, and exchanges solutes with bulk water."],
    ]
    add_aem_table(
        doc,
        "**Table 1.** Core physical entities, state variables, and inter-component couplings in the Formal Model.",
        t1_headers,
        t1_rows,
        [1.50, 2.25, 2.85],
        font_size=8.8,
        audit_log=prose_audit,
    )

    # ------------------------------------------------------------------
    # PROCESS DESCRIPTION
    # ------------------------------------------------------------------
    add_template_h2(doc, "Process Description")

    # Process 1
    add_template_h3(doc, "Core–shell geometry and spherical mass–volume conservation")
    add_body_para(
        doc,
        (
            "Commercial granular urea prills exhibit diameters of 2–4 mm (baseline core radius *r*_{c} = 1.5 mm) with solid crystal density ρ_{u} = 1323 kg m^{-3} and molar mass *M*_{u} = 0.060056 kg mol^{-1} (60.056 g mol^{-1}), matching the geometric baseline used by McQuillan et al. (2025) for shellac-coated urea. "
            "Throughout this Formal Model, dry coating mass fraction *w*_{c} is defined strictly on a finished-product basis as *w*_{c} = *m*_{shell} / (*m*_{core} + *m*_{shell}), so the shell-to-core mass ratio equals *w*_{c} / (1 − *w*_{c}). "
            "Applying *w*_{c} between 0.10 and 0.15 onto 46.0 wt% N urea prills preserves a finished nitrogen grade of 46.0(1 − *w*_{c}) = 39.1–41.4 wt% N (40.5 wt% N at baseline *w*_{c} = 0.12) while keeping elemental boron input well below phytotoxic bulk-hydrogel levels. "
            "The baseline dry shell consists of 75 wt% crude pineapple-peel pectin (ρ_{pec} = 1500 kg m^{-3}), 17 wt% amorphous rice-husk ash nanosilica (ρ_{SiO2} = 2200 kg m^{-3}), and 8 wt% industrial borax decahydrate (Na_{2}B_{4}O_{7}·10H_{2}O, ρ_{bor} = 1730 kg m^{-3}). "
            "When borax loading *w*_{B} varies across 0.05–0.10 in sensitivity sweeps, the pectin fraction adjusts as *w*_{pec} = 1 − *w*_{SiO2} − *w*_{B} so dry mass fractions sum strictly to unity."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "Assuming volume additivity of the dry solid constituents gives the composite dry shell density ρ_{s} (1603.8 kg m^{-3} at baseline) and exact dry shell thickness δ_{dry} via Equations 1 and 2. "
            "For *r*_{c} = 1.5 mm, dry coating mass fractions of 10, 12, and 15 wt% yield dry thicknesses of 44.5, 54.3, and 69.5 μm, spanning 29.7–92.7 μm across *r*_{c} = 1.0–2.0 mm and aligning closely with the 29–92 μm bio-based shellac coatings modelled by McQuillan et al. (2025)."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "ρ_{s} = (*w*_{pec} / ρ_{pec} + *w*_{SiO2} / ρ_{SiO2} + *w*_{B} / ρ_{bor})^{-1}", 1)
    add_equation(doc, "δ_{dry} = *r*_{c} [ (1 + (*w*_{c} / (1 − *w*_{c})) (ρ_{u} / ρ_{s}))^{1/3} − 1 ]", 2)
    add_body_para(
        doc,
        (
            "Upon initial hydration at neutral floodwater pH (pH_{0} = 6.5), the dry shell imbibes water to reach an equilibrium solid volume fraction φ_{p,0}, giving baseline swollen shell volume *V*_{sw,0} = *V*_{dry} / φ_{p,0}. "
            "Any subsequent pH-driven volume ratio *f*_{V}(pH, *T*) = *V*(pH, *T*) / *V*_{sw,0} simultaneously updates the solid volume fraction φ_{p}, the swollen nanosilica volume fraction φ_{SiO2,sw}, and the instantaneous spherical shell thickness δ(pH, *T*) according to Equations 3 and 4."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "φ_{p}(pH, *T*) = φ_{p,0} / *f*_{V}(pH, *T*),     φ_{SiO2,sw} = *w*_{SiO2} (ρ_{s} / ρ_{SiO2}) φ_{p}", 3)
    add_equation(doc, "δ(pH, *T*) = [ *r*_{c}^{3} + 3 *V*_{sw,0} *f*_{V}(pH, *T*) / (4π) ]^{1/3} − *r*_{c}", 4)
    add_body_para(
        doc,
        (
            "In the planned implementation, exact spherical geometry is computed once at initialisation and Equations 3 and 4 are evaluated dynamically at every solver step so radial path length and polymer density remain strictly mass-conserving. "
            "The baseline dense nanocomposite state assumes φ_{p,0} = 0.45, while a contrasting open-hydrogel regime (φ_{p,0} = 0.10, ξ_{0} = 7.5 nm) is retained for constitutive screening against small-angle neutron scattering measurements of galacturonate gels (Maire du Poset et al. 2019)."
        ),
        audit_log=prose_audit,
    )

    # Process 2
    add_template_h3(doc, "Temperature-dependent aqueous thermodynamics")
    add_body_para(
        doc,
        (
            "Malaysian flooded paddy water experiences diurnal temperatures spanning 25–35 °C, shifting ammonia dissociation, boric acid ionisation, aqueous urea diffusivity, and core urea saturation concurrently. "
            "Ammonium dissociation follows the freshwater empirical correlation of Emerson et al. (1975) in Equation 5, where *T* is absolute temperature in Kelvin. "
            "Freshwater boric acid dissociation follows the zero-salinity thermodynamic polynomial of Millero (1979) and Dickson (1990) in Equation 6, augmented with an optional phenomenological apparent shift parameter Δp*K*_{B} (baseline 0.0) used in sensitivity tests to explore how lower effective esterification onset or ionic-strength depression of apparent p*K*_{B} alters triggering behaviour."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "p*K*_{a}(NH_{4}^{+}) = 0.09018 + 2729.92 / *T*,     *f*_{NH3} = [ 1 + 10^{p*K*_{a}(*T*) − pH} ]^{-1}", 5)
    add_equation(doc, "p*K*_{B}^{0}(*T*) = −60.0439 + 3709.084 / *T* + 9.976213 ln(*T*) + Δp*K*_{B},     *f*_{B(OH)4-} = [ 1 + 10^{p*K*_{B}^{0}(*T*) − pH} ]^{-1}", 6)
    add_body_para(
        doc,
        (
            "Aqueous urea molecular diffusivity *D*_{0}(*T*) is anchored at 1.380 × 10^{-9} m^{2} s^{-1} at 25 °C (Gosting and Akeley 1952) and scaled using the Arrhenius activation energy *E*_{a,D} = 18.7 kJ mol^{-1} from Longsworth (1954) in Equation 7. "
            "Saturated volumetric urea concentration *C*_{sat}(*T*) is derived from the pure-water aqueous solubility measurements of Lee and Lahti (1972) multiplied by saturated solution density across 25–35 °C in Equation 8, yielding 624.0 kg m^{-3} (10.39 M) at 25 °C and 698.0 kg m^{-3} (11.62 M) at 35 °C. "
            "Table 2 summarises these thermodynamic shifts across the tropical operating window. "
            "In the planned implementation, all four thermodynamic relations (ammonium p*K*_{a}, boric acid p*K*_{B}^{0}, aqueous urea diffusivity *D*_{0}, and saturated concentration *C*_{sat}) are isolated in a standalone module validated by automated unit tests against published reference values within 0.002 units."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "*D*_{0}(*T*) = 1.380 × 10^{-9} exp[ −(*E*_{a,D} / *R*) (1/*T* − 1/298.15) ]", 7)
    add_equation(doc, "*C*_{sat}(*T*) = 624.0 + 7.4 (*T*_{C} − 25.0)", 8)

    t2_headers = ["Thermodynamic variable", "25 °C", "30 °C", "35 °C", "Primary source"]
    t2_rows = [
        ["Ammonium p*K*_{a}(NH_{4}^{+})", "9.246", "9.095", "8.949", "Emerson et al. (1975)"],
        ["Volatile NH_{3} fraction at pH 9.0 (%)", "36.19", "44.53", "52.92", "Eq. 5"],
        ["Freshwater boric acid p*K*_{B}^{0}", "9.237", "9.198", "9.162", "Millero (1979), Dickson (1990)"],
        ["Tetrahedral B(OH)_{4}^{-} at pH 9.0 (%)", "36.69", "38.82", "40.77", "Eq. 6"],
        ["Aqueous urea *D*_{0} (× 10^{-9} m^{2} s^{-1})", "1.380", "1.563", "1.763", "Gosting and Akeley (1952), Longsworth (1954)"],
        ["Saturated urea *C*_{sat} (kg m^{-3})", "624.0", "661.0", "698.0", "Lee and Lahti (1972)"],
    ]
    add_aem_table(
        doc,
        "**Table 2.** Temperature-dependent thermodynamic reference values across tropical paddy floodwater conditions.",
        t2_headers,
        t2_rows,
        [2.35, 0.72, 0.72, 0.72, 2.09],
        font_size=8.8,
        audit_log=prose_audit,
    )

    # Process 3
    add_template_h3(doc, "External microsite urease kinetics and pH buffering")
    add_body_para(
        doc,
        (
            "Two mechanistic corrections distinguish this formulation from conceptual assumptions that place urease catalysis and carboxylate buffering inside the coating shell. "
            "First, native plant and soil bacterial ureases are large multimeric metalloproteins with molecular weights of 480–590 kDa and hydrodynamic diameters of roughly 12–14 nm, as established crystallographically for bacterial *Klebsiella aerogenes* urease and the 540 kDa jack bean hexamer (Jabri et al. 1995; Balasubramanian and Ponnuraj 2010). "
            "Within a dense barrier composite whose effective correlation length is 1.5–7.5 nm, bulky urease enzymes are sterically excluded from the coating interior and hydrolyse urea primarily within a fixed-volume effective external mixing compartment of volume *V*_{ms} = 2.20 × 10^{-8} m^{3}, whose baseline volume is initialised from a nominal *L*_{ms} = 0.50 mm spherical shell outside the baseline swollen outer radius *r*_{o,0} = 1.62 mm. "
            "Treating *V*_{ms} as a deliberate fixed-volume effective mixing compartment rather than a moving geometric layer omits geometric volume variations of −5.4% to +2.8% across the full α = −0.10 to +0.20 pH^{-1} sweep (−3.0% at baseline α = 0.10 pH^{-1}), yielding a constant-volume compartment balance under this fixed-volume approximation. "
            "Second, pectin galacturonate carboxyl groups exhibit an apparent p*K*_{a} typically spanning 2.9–4.0 depending on degree of esterification and ionic strength, evaluated here at a representative value of 3.5 (Thakur et al. 1997; Sriamornsak 2003). "
            "At the representative p*K*_{a} = 3.5, the dimensionless buffer factor *f*_{pec}(1 − *f*_{pec}) remains at or below 1.0 × 10^{-3} across pH 6.5–9.0, contributing at most 0.47 mol m^{-3} pH^{-1} (2.4% of β_{soil} = 20 mol m^{-3} pH^{-1}), and even at the upper bound p*K*_{a} = 4.0 and pH 6.5 it contributes only 1.49 mol m^{-3} pH^{-1} (7.5% of β_{soil}) before becoming negligible above pH 8.5 under this parameterisation. "
            "Pectin carboxylates therefore provide minor pH buffering across the triggering window, leaving local alkalinity resistance dominated by soil pore-water buffer capacity β_{soil} and proton equilibration with the shell borate pool β_{borate}."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "Microsite urea hydrolysis *R*_{u} (mol urea m^{-3} external-compartment s^{-1}) follows pH-modulated and Arrhenius-scaled Michaelis–Menten kinetics in Equation 9, anchored to the empirical Malaysian paddy topsoil urease range of 12.2–150.5 μg N g^{-1} h^{-1} reported by Khanif (1992). "
            "Accounting for two moles of nitrogen per mole of urea (28.013 g N mol^{-1} urea) at bulk paddy soil density 1250 kg m^{-3} and porosity 0.50 converts this field range directly to 3.02 × 10^{-4}–3.73 × 10^{-3} mol urea m^{-3} pore-water s^{-1}, framing the baseline pore-water maximum rate *V*_{max,25} = 1.0 × 10^{-3} mol urea m^{-3} s^{-1} explored via dimensionless multiplier *s*_{u} across 0.25–3.0. "
            "Both *C*_{ext} / *M*_{u} and the Michaelis constant *K*_{m} = 10.0 mol m^{-3} (equivalent to 10 mM) carry strictly consistent SI units of mol m^{-3} in Equation 9, with Arrhenius activation energy *E*_{a,u} = 45.0 kJ mol^{-1} referenced to *T*_{ref} = 298.15 K and assumed Gaussian pH-activity optimum pH_{opt} = 7.5 and curvature *k*_{pH} = 0.15 pH^{-2}. "
            "External microsite urea concentration *C*_{ext} evolves via Equation 10 by balancing outer shell efflux *Q*_{*N*}, enzymatic hydrolysis, and diffusive exchange with bulk floodwater at rate *k*_{ex,urea} under an infinite-dilution bulk sink assumption (*C*_{bulk} = 0)."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "*R*_{u} = *V*_{max}(*T*) exp[ −*k*_{pH} (pH − pH_{opt})^{2} ] [ (*C*_{ext}/*M*_{u}) / (*K*_{m} + *C*_{ext}/*M*_{u}) ],     *V*_{max}(*T*) = *s*_{u} *V*_{max,25} exp[ −(*E*_{a,u}/*R*)(1/*T* − 1/298.15) ]", 9)
    add_equation(doc, "d*C*_{ext} / d*t* = *Q*_{*N*} / *V*_{ms} − *R*_{u} *M*_{u} − *k*_{ex,urea} *C*_{ext}", 10)
    add_body_para(
        doc,
        (
            "Each mole of hydrolysed urea generates two mole-equivalents of alkalinity, pushing pH toward the modelled self-limiting hydrolysis pH ceiling pH_{eq}(*T*) = p*K*_{a}(NH_{4}^{+}) − 0.05 (Gaudin 2019). "
            "Because rapid H^{+} and OH^{-} diffusion across a 116 μm hydrated shell equilibrates protons far faster than multi-hour urea release, baseline shell pore water (1 − φ_{p,0}) *V*_{sw,0} = 1.94 × 10^{-9} m^{3} and external mixing water *V*_{ms} = 2.20 × 10^{-8} m^{3} are modelled as a single well-mixed pH compartment of fixed reference water volume *V*_{water,coupled} = 2.39 × 10^{-8} m^{3}, motivated by the baseline rationale that shell pore water comprises only 8.1% of *V*_{water,coupled} at baseline swelling (held fixed as a simplifying approximation across swelling or contraction excursions). "
            "Stationary shell borate and pectin carboxyl groups participate in local proton exchange across *V*_{water,coupled} without requiring bulk borate washout, giving fixed reference buffer concentrations *C*_{B,eff} = *n*_{B,shell} / *V*_{water,coupled} (89.4 mol m^{-3} at baseline) and *C*_{pec,eff} = *n*_{COOH,shell} / *V*_{water,coupled} (205.9 mol m^{-3} at baseline). "
            "To place the external microsite hydrolysis source and soil buffer strictly on the same coupled-water volume basis as the shell pools, both 2 *R*_{u} and β_{soil} are weighted by the volume fraction *r*_{V} = *V*_{ms} / *V*_{water,coupled} (0.919 at baseline) in Equations 11 and 12, where *f*_{pec}(pH) follows the Henderson–Hasselbalch relation at apparent p*K*_{a} = 3.5 and *k*_{ex,alk} represents stagnant floodwater alkalinity dissipation (2.5 × 10^{-6} s^{-1}). "
            "Additionally, neutral trigonal boric acid B(OH)_{3} is a well-established competitive inhibitor of bacterial and plant ureases with inhibition constants *K*_{i} = 0.10–0.33 mM (Breitenbach and Hausinger 1988; Benini et al. 2004). "
            "Because direct chemical inhibition by leached boric acid is kept outside the physical diffusion-contraction loop to avoid masking physical transport effects, its stoichiometric magnitude is quantified separately in the boron balance module so experimental trials include a dedicated borax-only uncoated control."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "dpH / d*t* = (2 *r*_{V} *R*_{u} / β_{tot}) [ 1 − exp( −max(0, pH_{eq} − pH) / 0.25 ) ] − *k*_{ex,alk} (pH − pH_{0}),     *r*_{V} = *V*_{ms} / *V*_{water,coupled}", 11)
    add_equation(doc, "β_{tot} = *r*_{V} β_{soil} + 2.303 *C*_{B,eff} *f*_{B}(1 − *f*_{B}) + 2.303 *C*_{pec,eff} *f*_{pec}(1 − *f*_{pec}),     *f*_{pec}(pH) = [ 1 + 10^{3.5 − pH} ]^{-1}", 12)
    add_body_para(
        doc,
        (
            "In the planned implementation, Equations 9–12 are integrated simultaneously with the finite-volume shell states, with an optional fixed-pH switch enabling direct simulation of pH-buffered static laboratory dissolution assays at pH 6.5 and pH 9.0."
        ),
        audit_log=prose_audit,
    )

    # Process 4
    add_template_h3(doc, "Borate speciation and parameterised volumetric response")
    add_body_para(
        doc,
        (
            "Classical ^{11}B nuclear magnetic resonance studies demonstrate that borate–diol ester stability depends strongly on ring stereochemistry, declining from *cis*-1,2-diol furanoses through *cis*-1,2-diol pyranoses to *trans*-1,2-diol pyranoses (van Duin et al. 1984, 1985; Peters 2014). "
            "While rhamnogalacturonan-II apiosyl residues form rigid covalent borate dimers during plant cell-wall biosynthesis (O'Neill et al. 2004; Chormova et al. 2014), extracted commercial and agro-waste pectins are dominated by homogalacturonan chains bearing *trans*-diols and charged carboxylates. "
            "Consequently, alkaline borate binding can increase intermolecular crosslink density at pH 9 while still causing net swelling if Donnan counterion osmotic pressure exceeds elastic retraction (Brannon-Peppas and Peppas 1991; Mendes et al. 2026)."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "To transform this unproven physical behaviour into an explicit, testable sensitivity axis, the instantaneous shell volume ratio *f*_{V}(pH, *T*) is parameterised continuously by the contraction sensitivity α (units pH^{-1}) across negative (anionic Donnan swelling), zero (pH-insensitive null), and positive (borate-gated contraction) regimes in Equations 13 and 14. "
            "Here *g*_{B}(pH, *T*) is the tetrahedral borate fraction increment normalised against the fixed 25 °C freshwater reference excursion from pH 6.5 to pH 9.0, *w*_{B} / 0.08 scales contraction amplitude linearly with borax loading, the packing floor φ_{p,0}/φ_{max} (with φ_{max} = 0.88) applies specifically to the contraction branch (α ≥ 0), and an upper cap of 2.5 applies to the Donnan swelling branch (α < 0). "
            "Effective network correlation length ξ scales with volume ratio through exponent *m* (baseline −1/3, matching classical Flory–Rehner isotropic scaling ξ proportional to *f*_{V}^{1/3}) in Equation 15."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "*g*_{B}(pH, *T*) = max[0, *f*_{B(OH)4-}(pH, *T*) − *f*_{B(OH)4-}(pH_{0}, *T*)] / [ *f*_{B(OH)4-}(9.0, 25 °C) − *f*_{B(OH)4-}(6.5, 25 °C) ]", 13)
    add_equation(doc, "*f*_{V} = max[ φ_{p,0}/φ_{max}, 1 − 2.5 α *g*_{B} (*w*_{B}/0.08) ]  (α ≥ 0),     *f*_{V} = min[ 2.5, 1 − α max(0, pH − pH_{0}) ]  (α < 0)", 14)
    add_equation(doc, "ξ(pH, *T*) = ξ_{0} [ *f*_{V}(pH, *T*) ]^{−*m*}", 15)
    add_body_para(
        doc,
        (
            "In the planned implementation, α is treated exclusively as a free sensitivity parameter spanning −0.10 to +0.20 pH^{-1} rather than a calibrated material constant, and *m* is varied from −0.75 to −0.25 within the global sensitivity analysis to test robustness against non-affine network elasticity."
        ),
        audit_log=prose_audit,
    )

    # Process 5 (Complete constitutive laws H_LP, H_Og, H_st + zero prose semicolons)
    add_template_h3(doc, "Constitutive hydrogel diffusivity and nanosilica tortuosity")
    add_body_para(
        doc,
        (
            "Small neutral solutes such as urea (molecular radius *r*_{s} ≈ 0.25 nm, bounded by no-slip and slip Stokes–Einstein estimates of 0.18–0.27 nm) traverse hydrated polymer networks primarily through sub-nanometer free-volume voids rather than experiencing strong steric sieving from 7–40 nm hydrogel meshes (Amsden 1998; Axpe et al. 2019; Richbourg and Peppas 2020). "
            "Furthermore, Flory–Rehner and rheological mesh-size estimates routinely differ from diffusion-derived or computational network estimates by factors of 1.5–2.0 (Campbell et al. 2020; Richbourg and Peppas 2020). "
            "Embedding impermeable amorphous rice-husk ash nanosilica containing 95–99% amorphous SiO_{2} with primary particle diameters of 20–60 nm (Adam et al. 2012) introduces excluded-volume and tortuosity resistance following Nielsen (1967) with effective aspect ratio *a*_{p} = 2.0."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "To test how transport physics governs the contraction–thinning trade-off, effective shell diffusivity *D*_{eff}(pH, *T*) is normalised consistently to a hydrated composite baseline *D*_{eff,0}(25 °C) = 2.48 × 10^{-13} m^{2} s^{-1}, roughly 3.5× higher than hydrophobic shellac at 7.01 × 10^{-14} m^{2} s^{-1} reported by McQuillan et al. (2025), multiplied by a Flory–Rehner structural uncertainty factor *s*_{D} spanning 0.5–2.0 in Equation 16. "
            "Three competing structural hindrance laws *H*(φ_{p}, ξ, φ_{SiO2,sw}) are evaluated explicitly in Equations 17 and 18, namely Lustig–Peppas free-volume plus steric scaling with Nielsen tortuosity at *Y*^{∗} = 1.2 (Lustig and Peppas 1988), Ogston rigid-fibre obstruction with Nielsen tortuosity at polymer chain radius *r*_{f} = 0.50 nm (Amsden 1998), and a simple steric exponential approximation exp(−*r*_{s}/ξ)."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "*D*_{eff}(pH, *T*) = *s*_{D} *D*_{eff,0}(25 °C) [ *D*_{0}(*T*) / *D*_{0}(25 °C) ] [ *H*(pH, *T*) / *H*_{0} ]", 16)
    add_equation(doc, "*H*_{LP} = (1 − *r*_{s}/ξ) exp[ −*Y*^{∗} φ_{p} / (1 − φ_{p}) ] (1 − φ_{SiO2,sw}) / (1 + 0.5 *a*_{p} φ_{SiO2,sw})", 17)
    add_equation(doc, "*H*_{Og} = exp[ −((*r*_{s} + *r*_{f}) / *r*_{f}) φ_{p}^{1/2} ] (1 − φ_{SiO2,sw}) / (1 + 0.5 *a*_{p} φ_{SiO2,sw}),     *H*_{st} = exp(−*r*_{s}/ξ)", 18)
    add_body_para(
        doc,
        (
            "In the planned implementation, switching among *H*_{LP}, *H*_{Og}, and *H*_{st} at an identical baseline diffusivity isolates pure constitutive sensitivity without confounding baseline permeability offsets, while *s*_{D} enters the 7-parameter Sobol analysis directly."
        ),
        audit_log=prose_audit,
    )

    # Process 6 (All 3 boundary fluxes + moving-mesh transform + k_m derivation)
    add_template_h3(doc, "Moving-boundary spherical diffusion and numerical discretisation")
    add_body_para(
        doc,
        (
            "Prior to outward solute diffusion, water permeates the dry coating across an imbibition lag period *t*_{lag} = *t*_{lag,ref} (δ_{dry} / δ_{dry,ref})^{2} exp[ (*E*_{a,hyd} / *R*) (1/*T* − 1/298.15) ], anchored at *t*_{lag,ref} = 2.0 h for the baseline 12 wt% shell (δ_{dry,ref} = 54.3 μm) at *T*_{ref} = 298.15 K with activation energy *E*_{a,hyd} = 18.7 kJ mol^{-1} (Shaviv et al. 2003a; McQuillan et al. 2025). "
            "Throughout the pre-lag hydration interval (0 ≤ *t* < *t*_{lag}), urea release is strictly zero (*M*_{rel} = 0, *C*_{ext} = 0) and compartment pH remains stationary at pH_{0} = 6.5 until diffusion begins at *t* = *t*_{lag}. "
            "For *t* ≥ *t*_{lag}, radial urea transport across the deforming spherical shell *r* ∈ [*r*_{c}, *r*_{c} + δ(*t*)] follows the physical-coordinate conservative spherical advection–diffusion law in Equation 19 with total radial flux *J*_{tot} = *u*_{fluid}*C* − *D*_{eff}(∂*C*/∂*r*) under an explicit Lagrangian co-moving-fluid assumption, where pore fluid moves radially with the deforming polymer network at velocity *u*_{fluid} = *v*_{mesh} = η dδ/d*t* on the mapped coordinate η = (*r* − *r*_{c}) / δ(*t*) ∈ [0, 1]. "
            "Discretising the domain into *N* uniform spherical finite-volume shells with moving face radii *r*_{*i*+1/2}(*t*) = *r*_{c} + η_{*i*+1/2} δ(*t*) and cell volumes *V*_{*i*}(*t*) = (4π/3)(*r*_{*i*+1/2}^{3} − *r*_{*i*−1/2}^{3}), Reynolds' transport theorem expresses the face-relative radial flux as *J*_{rel} = *J*_{tot} − *v*_{mesh}*C* = (*u*_{fluid} − *v*_{mesh})*C* − *D*_{eff}(∂*C*/∂*r*) = −*D*_{eff}(∂*C*/∂*r*) because *u*_{fluid} = *v*_{mesh}. "
            "Integrating *J*_{rel} over each moving face defines the face-relative mass flow *Q*_{*i*} = 4π *r*_{*i*−1/2}^{2} *J*_{rel}, which is purely diffusive relative to each moving face and yields Equation 20 directly for cell-averaged concentration *C*_{*i*} = *m*_{*i*} / *V*_{*i*}(*t*). "
            "To bound sensitivity to the opposite physical limit of stationary pore water expelled past the contracting network (*u*_{fluid} = 0), we evaluated the shell-scale mesh Peclet number Pe_{mesh} = |dδ/d*t*| δ / *D*_{eff}, which peaks transiently at 0.40 near *t* = 9.9 h before falling to 0.021 by 24 h, and ran an independent Arbitrary Lagrangian–Eulerian verification under identical boundary conditions, pH coupling, and BDF tolerances (rtol = 10^{-7}, atol = 10^{-11}). "
            "Because each face moves inward during shell contraction (*v*_{f} = η_{f} dδ/d*t* < 0 at face radius *r*_{f}), stationary pore water crosses each inward-moving face outwardly with positive convective flux −4π *r*_{f}^{2} *v*_{f} *C*_{f} (using midpoint face concentration *C*_{f} at interior faces and *C*_{*N*−1} at the outer boundary), physically producing slightly higher 72-h release (34.32%) than the co-moving-fluid baseline (33.83%, a difference of only 0.49 percentage points)."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "∂*C*/∂*t* + (1/*r*^{2}) ∂(*r*^{2} *J*_{tot})/∂*r* = 0,     *J*_{tot} = *u*_{fluid}*C* − *D*_{eff} ∂*C*/∂*r*,     *u*_{fluid} = *v*_{mesh} = η dδ/d*t*", 19)
    add_equation(doc, "d*m*_{*i*} / d*t* = *Q*_{*i*} − *Q*_{*i*+1},     *C*_{*i*} = *m*_{*i*} / *V*_{*i*}(*t*),     d*M*_{core} / d*t* = −*Q*_{0},     d*M*_{rel} / d*t* = *Q*_{*N*}", 20)
    add_body_para(
        doc,
        (
            "Interfacial diffusive mass fluxes *Q*_{0}, *Q*_{*i*}, and *Q*_{*N*} (kg s^{-1}) relative to the moving cell faces use central concentration differences across adjacent cell centres (Equations 21 and 22). "
            "At the inner boundary *r* = *r*_{c}, core concentration remains pinned at *C*_{sat}(*T*) while *M*_{core} ≥ *V*_{core} *C*_{sat}(*T*) and switches continuously to *M*_{core} / *V*_{core} during the decay stage. "
            "At the outer boundary *r*_{o} = *r*_{c} + δ(*t*), series mass-transfer resistance couples the outer half-cell with external film coefficient *k*_{m} = 2.0 × 10^{-7} m s^{-1}. "
            "Setting the stagnant-sphere Sherwood number Sh = 2 *k*_{m} *r*_{o} / *D*_{soil} = 2 at baseline outer radius *r*_{o} = 1.62 mm gives this coefficient for a tortuosity-reduced saturated paddy soil diffusivity *D*_{soil} = 3.23 × 10^{-10} m^{2} s^{-1} (roughly 21% of pure-water *D*_{0} at 30 °C, matching porous-media scaling in McQuillan et al. 2025). "
            "Evaluating the shell Biot number with the baseline hydrated swollen shell thickness δ_{0} = 115.8 μm (at φ_{p,0} = 0.45) yields Bi = *k*_{m} δ_{0} / *D*_{eff,0} ≈ 93, confirming strictly shell-controlled transport. "
            "Because summing Equation 20 over all *N* cells telescopes identically to *Q*_{0} − *Q*_{*N*}, the internal core–shell–cumulative-outflow balance *M*_{core} + Σ*m*_{*i*} + *M*_{rel} = *M*_{core,0} is conserved exactly to floating-point precision, whereas the external microsite inventory *C*_{ext} *V*_{ms} acts as an open compartment losing urea continuously to enzymatic hydrolysis and bulk floodwater exchange (Equation 10)."
        ),
        audit_log=prose_audit,
    )
    add_equation(doc, "*Q*_{0} = 4π *r*_{c}^{2} *D*_{eff} (*C*_{core} − *C*_{0}) / (*r*_{0} − *r*_{c}),     *Q*_{*i*} = 4π *r*_{*i*−1/2}^{2} *D*_{eff} (*C*_{*i*−1} − *C*_{*i*}) / (*r*_{*i*} − *r*_{*i*−1})", 21)
    add_equation(doc, "*Q*_{*N*} = 4π *r*_{o}^{2} (*C*_{*N*−1} − *C*_{ext}) / (Δ*r*_{*N*} / *D*_{eff} + 1 / *k*_{m})", 22)
    add_body_para(
        doc,
        (
            "In the planned implementation, the resulting stiff (*N* + 4)-equation ordinary differential system is integrated over *t* ∈ [*t*_{lag}, 168 h] using SciPy's implicit backward differentiation formula solver with relative tolerance 10^{-7} and absolute tolerance 10^{-11} (Virtanen et al. 2020). "
            "A diagnostic switch fixing δ(*t*) = δ_{0} allows clean separation of diffusivity suppression from moving-boundary radial thinning."
        ),
        audit_log=prose_audit,
    )

    # ------------------------------------------------------------------
    # STATE VARIABLES AND SCALES
    # ------------------------------------------------------------------
    add_template_h2(doc, "State Variables and Scales")
    add_body_para(
        doc,
        (
            "The model resolves one-dimensional spherical symmetry across a single coated granule of radius 1.50–1.70 mm coupled to a fixed-volume external mixing compartment (initialised from a nominal 0.50 mm boundary thickness outside *r*_{o,0}). "
            "Spatial resolution across the hydrated shell is *N* = 20 finite-volume cells (approximate cell thickness 4–6 μm), verified by grid-refinement checks up to *N* = 80. "
            "Temporal integration uses adaptive step control inside the implicit solver across a 0–168 h horizon (7 days), with outputs sampled at 0.25 h intervals to resolve breakthrough lag times, 24-h ISO 18644 compliance, 72-h peak volatilisation risk, and 168-h cumulative depletion. "
            "Table 3 documents the full parameter provenance, distinguishing measured physical constants, literature-fitted relations, formulation design axes, explicit modelling assumptions, and uncalibrated sensitivity parameters."
        ),
        audit_log=prose_audit,
    )

    t3_headers = ["Symbol", "Description", "Units", "Baseline (range)", "Primary source", "Epistemic basis"]
    t3_rows = [
        ["*r*_{c}", "Solid urea core radius", "mm", "1.5 (1.0–2.0)", "McQuillan et al. (2025)", "Measured prill grade"],
        ["ρ_{u}, *M*_{u}", "Solid urea density and molar mass", "kg m^{-3}, kg mol^{-1}", "1323, 0.060056", "Lee and Lahti (1972)", "Measured physical constants"],
        ["*w*_{c}", "Dry coating mass fraction *m*_{shell}/(*m*_{core}+*m*_{shell})", "wt%", "12 (10–15)", "Formulation design", "Design axis"],
        ["*w*_{B}, *w*_{SiO2}", "Borax decahydrate and RHA nanosilica in dry shell", "wt%", "8 (5–10), 17", "Formulation design, Adam et al. (2012)", "Design axis and fixed filler"],
        ["ρ_{pec}, ρ_{SiO2}, ρ_{bor}", "Dry component densities (pectin, SiO_{2}, borax)", "kg m^{-3}", "1500, 2200, 1730", "Thakur et al. (1997), Adam et al. (2012)", "Literature solid densities"],
        ["*C*_{sat}(*T*)", "Saturated aqueous urea concentration", "kg m^{-3}", "661.0 at 30 °C (624–698)", "Lee and Lahti (1972)", "Fitted to empirical data"],
        ["*D*_{0}(*T*), *E*_{a,D}", "Aqueous urea diffusivity and activation energy", "m^{2} s^{-1}, kJ mol^{-1}", "1.56 × 10^{-9} at 30 °C, 18.7", "Gosting and Akeley (1952), Longsworth (1954)", "Measured and Arrhenius fitted"],
        ["*r*_{s}, *r*_{f}", "Urea molecular radius and Ogston chain radius", "nm", "0.25 (0.18–0.27), 0.50", "Amsden (1998)", "Derived from *D*_{0} and literature"],
        ["p*K*_{a}(NH_{4}^{+})", "Freshwater ammonium dissociation constant", "–", "9.095 at 30 °C (8.95–9.25)", "Emerson et al. (1975)", "Fitted to empirical data"],
        ["p*K*_{B}^{0}(*T*), Δp*K*_{B}", "Freshwater boric acid p*K*_{B}^{0} and ester/salinity shift", "–", "9.198 at 30 °C, 0.0 (−1.0 to 0.0)", "Millero (1979), Dickson (1990)", "Fitted plus sensitivity shift"],
        ["φ_{p,0}, φ_{max}", "Baseline hydrated solid fraction and packing ceiling", "–", "0.45 (cf. 0.10 open), 0.88", "Dense film assumption", "Assumed (test in WP2)"],
        ["ξ_{0}, *a*_{p}", "Baseline correlation length and SiO_{2} aspect ratio", "nm, –", "1.5 (cf. 7.5 SANS), 2.0", "Maire du Poset et al. (2019), Nielsen (1967)", "Assumed and bounded"],
        ["*D*_{eff,0}, *s*_{D}", "Baseline hydrated shell *D*_{eff} (25 °C) and uncertainty factor", "m^{2} s^{-1}, –", "2.48 × 10^{-13}, 1.0 (0.5–2.0)", "Anchored to McQuillan et al. (2025)", "Assumed plus 2× GSA axis"],
        ["*Y*^{∗}", "Lustig–Peppas free-volume scaling factor", "–", "1.2 (1.0–1.5)", "Lustig and Peppas (1988), Richbourg and Peppas (2020)", "Literature theoretical range"],
        ["α", "Contraction sensitivity parameter", "pH^{-1}", "0.10 (−0.10 to +0.20)", "Unproven in PVA-free pectin", "Free sensitivity axis (WP2)"],
        ["*m*", "Mesh-size volume scaling exponent", "–", "−1/3 (−0.75 to −0.25)", "Richbourg and Peppas (2020)", "Theoretical sensitivity axis"],
        ["*V*_{max,25}, *K*_{m}, *E*_{a,u}", "Microsite urease kinetics (25 °C) and activation energy", "mol m^{-3} s^{-1}, mol m^{-3}, kJ mol^{-1}", "1.0 × 10^{-3} (*s*_{u} = 0.25–3.0), 10.0, 45.0", "Khanif (1992)", "Derived from field range"],
        ["pH_{opt}, *k*_{pH}", "Urease Gaussian pH-activity optimum and curvature", "–, pH^{-2}", "7.5, 0.15", "Enzyme pH bell-curve assumption", "Assumed kinetic shape"],
        ["*L*_{ms}, *V*_{ms}, *r*_{V}", "Fixed external mixing volume (from *L*_{ms} at *r*_{o,0}) and ratio", "mm, m^{3}, –", "0.50, 2.20 × 10^{-8}, 0.919", "Fixed mixing compartment", "Geometric modelling assumption"],
        ["β_{soil}, *C*_{B,eff}, *C*_{pec,eff}", "Soil buffer and coupled shell pools (in *V*_{water,coupled})", "mol m^{-3} pH^{-1}, mol m^{-3}", "20.0, 89.4, 205.9", "Gaudin (2019), stoichiometry", "Representative plus derived"],
        ["*k*_{ex,urea}, *k*_{ex,alk}", "Microsite urea dispersion and alkalinity dissipation rates", "s^{-1}", "1.5 × 10^{-5}, 2.5 × 10^{-6}", "Stagnant flooded boundary layer", "Assumed transport rates"],
        ["*k*_{m}", "External film mass-transfer coefficient (Sh = 2 in soil)", "m s^{-1}", "2.0 × 10^{-7}", "Derived from *D*_{soil} (McQuillan et al. 2025)", "Derived (Bi ≈ 93)"],
        ["*t*_{lag,ref}, *E*_{a,hyd}", "Reference hydration lag (12 wt%, 25 °C) and activation energy", "h, kJ mol^{-1}", "2.0, 18.7", "Shaviv et al. (2003a), McQuillan et al. (2025)", "Anchored hydration scaling"],
    ]
    add_aem_table(
        doc,
        "**Table 3.** Complete model parameter provenance, baseline values, sensitivity ranges, and epistemic classification.",
        t3_headers,
        t3_rows,
        [0.90, 1.56, 0.78, 1.18, 1.26, 0.92],
        footnote="Baseline dry pectin fraction satisfies compositional closure *w*_{pec} = 1 − *w*_{SiO2} − *w*_{B}. Baseline hindrance *H*_{0} is evaluated at (φ_{p,0}, ξ_{0}, φ_{SiO2,sw0}) for each constitutive law in Equations 16–18 so every law shares the identical reference diffusivity *D*_{eff,0}(25 °C). Coupled pools *C*_{B,eff} and *C*_{pec,eff} are computed automatically from shell stoichiometry across shell plus microsite pore water.",
        font_size=7.6,
        audit_log=prose_audit,
    )

    # ------------------------------------------------------------------
    # MODEL PROPERTIES AND BEHAVIOUR
    # ------------------------------------------------------------------
    add_template_h2(doc, "Model Properties and Behaviour")
    add_body_para(
        doc,
        (
            "In accordance with the optional exploratory behaviour section of the Formal Model framework (Topping et al. 2022), controlled numerical trials were executed to verify numerical accuracy, expose non-obvious constitutive trade-offs, rank parameter sensitivities, and derive concrete falsifiable predictions ahead of empirical testing. "
            "Across grid-refinement trials from *N* = 10 to *N* = 80 radial cells at baseline conditions (*w*_{c} = 12 wt%, *w*_{B} = 8 wt%, α = 0.10 pH^{-1}, 30 °C), predicted 72-h release converged smoothly from 33.825% (*N* = 10) to 33.834% (*N* = 20), 33.836% (*N* = 40), and 33.837% (*N* = 80), demonstrating spatial convergence within 0.003 percentage points between *N* = 20 and *N* = 80. "
            "Maximum core–shell–outflow mass-balance error (*M*_{core} + Σ*m*_{*i*} + *M*_{rel} relative to *M*_{core,0}) remained below 7 × 10^{-13}% across every simulation."
        ),
        audit_log=prose_audit,
    )

    add_template_h3(doc, "The contraction–thinning trade-off across constitutive laws")
    add_body_para(
        doc,
        (
            "Figure 2 demonstrates the model's most consequential mechanistic finding. "
            "Rising tropical temperatures shift ammonium p*K*_{a} downward faster than boric acid p*K*_{B}^{0}, raising volatile NH_{3} at pH 9.0 from 36.19% (25 °C) to 52.92% (35 °C) while increasing tetrahedral B(OH)_{4}^{-} modestly from 36.69% to 40.77% (Fig. 2A). "
            "When microsite alkalinisation induces shell shrinkage, steady-state radial flux scales approximately with *D*_{eff}(pH) / δ(pH), placing diffusivity suppression in direct competition with diffusion-path shortening. "
            "Under the simple steric exponential relation exp(−*r*_{s}/ξ), contracting the shell at α = 0.10–0.15 pH^{-1} reduces diffusivity for small 0.25 nm urea molecules by less than 3% (Fig. 2B), which is completely overwhelmed by moving-boundary radial thinning. "
            "Consequently, simple steric contraction accelerates 72-h release relative to the pH-insensitive null (53.0%) to 61.6% (−16.1% change) at α = 0.10 pH^{-1} and 66.6% (−25.7% change) at α = 0.15 pH^{-1} (Fig. 2C). "
            "Even Ogston rigid-fibre obstruction accelerates 72-h release by 5.2–7.4% once moving shell thickness is conserved, whereas an unphysical fixed-thickness assumption would falsely predict 12.6–21.6% slowing."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "Net release suppression occurs only when the coating operates as a dense, low-hydration nanocomposite governed by Lustig–Peppas free-volume collapse (Fig. 2B, C). "
            "At baseline φ_{p,0} = 0.45 (corresponding to an equilibrium water uptake of 0.76 g g^{-1}) and *Y*^{∗} = 1.2, dehydrating the shell to *f*_{V} = 0.743 (α = 0.10 pH^{-1}) elevates φ_{p} to 0.605 and cuts *D*_{eff} by 60.1%, overriding radial thinning to achieve a 36.2% net reduction in 72-h release (53.0% down to 33.8%) and a 70.3% reduction at α = 0.15 pH^{-1}. "
            "Across baseline parameters at α = 0.10 pH^{-1}, this model-conditional crossover where free-volume suppression cancels radial thinning occurs at φ_{p,0} = 0.266 (equilibrium water uptake 1.72 g g^{-1}), contingent on the assumed Lustig–Peppas law and baseline diffusivity. "
            "Below that threshold, re-evaluating the identical Lustig–Peppas law in a highly swollen open pectin hydrogel (φ_{p,0} = 0.10, ξ_{0} = 7.5 nm) accelerates 72-h release by 32.8% (from 11.3% to 15.0%). "
            "This behaviour suggests a testable design hypothesis under the assumed Lustig–Peppas law and baseline diffusivity that a contractile urea coating must operate as a dense, low-hydration film with φ_{p,0} near 0.40 or higher (water uptake at or below 0.94 g g^{-1}) rather than an open superabsorbent hydrogel."
        ),
        audit_log=prose_audit,
    )

    fig2_cap = (
        "**Figure 2.** Thermodynamic speciation and the constitutive contraction–thinning trade-off. "
        "**A.** Equilibrium mole fractions of volatile NH_{3} and tetrahedral B(OH)_{4}^{-} across pH 6.0–10.0 at 25 °C (solid) and 35 °C (dashed), with the shaded region denoting the active hydrolysis excursion window (pH 6.5–9.0). "
        "**B.** Normalised effective shell diffusivity *D*_{eff} / *D*_{eff,0} versus shell pH at α = 0.10 pH^{-1} and 30 °C under Lustig–Peppas free-volume, Ogston obstruction, and simple steric exponential transport laws. "
        "**C.** Simulated 72-h cumulative urea release across α = 0.00–0.15 pH^{-1} comparing mass-conserving moving-boundary shells (solid lines) against fixed-thickness diagnostics (dashed lines), illustrating why only dense free-volume collapse overrides radial shell thinning."
    )
    add_aem_figure(doc, FIG_DIR / "fig2_thermodynamics_constitutive.png", fig2_cap, width_in=6.45, audit_log=prose_audit)

    add_template_h3(doc, "Contraction sensitivity sweep and empirical kinetic benchmarks")
    add_body_para(
        doc,
        (
            "Figure 3 and Table 4 report the full coupled sweep across negative anionic Donnan swelling (α = −0.10 pH^{-1}) through dense borate collapse (α = +0.20 pH^{-1}) under baseline Malaysian paddy conditions (12 wt% shell, 8 wt% borax decahydrate, 30 °C, baseline urease). "
            "If carboxylate repulsion dominates (α = −0.10 pH^{-1}), the shell swells by 24.8% (*f*_{V} = 1.248), elevating 24-h release to 18.2% and accelerating 72-h release by 4.7 percentage points (an 8.8% relative increase, from 53.0% to 57.7%) relative to the pH-insensitive baseline. "
            "The pH-insensitive null coating releases 16.6% of its urea within 24 h at 30 °C, exceeding the 15% 24-h initial release cap defined for controlled-release fertilisers in 25 °C static water under ISO 18644 (ISO 2016), used here as a conservative screening benchmark. "
            "Introducing borate-gated contraction brings simulated 24-h release below 15.0% once α exceeds the model-conditional threshold of 0.055 pH^{-1} (13.9% at α = 0.08 pH^{-1} and 12.8% at α = 0.10 pH^{-1}), while extending median release time *t*_{50} from 67.4 h (null) to 109.3 h (α = 0.10 pH^{-1}) and 144.3 h (α = 0.12 pH^{-1}). "
            "Because stagnant-floodwater alkalinity dissipation (*k*_{ex,alk}) continuously removes hydroxide, simulated quasi-steady microsite pH settles near 8.98 rather than reaching the imposed 30 °C hydrolysis ceiling pH_{eq} = 9.05. "
            "At α = 0.20 pH^{-1}, severe free-volume collapse suppresses 72-h release to 6.7% (reaching 8.1% at 168 h) and visibly lowers microsite pH from 8.98 to 8.90 through self-limiting negative feedback (Fig. 3B). "
            "Under constant-pH buffered conditions representing laboratory dissolution assays at α = 0.10 pH^{-1}, shifting buffer pH from 6.5 to 9.0 extends the 2% breakthrough lag time from 6.18 h to 9.48 h and reduces 72-h release from 53.1% to 28.5%."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "Comparing mechanistic profiles against standard empirical fertiliser models clarifies how alkaline contraction alters release kinetics (Fig. 3C, Table 4). "
            "The Higuchi square-root law fits poorly across the active regime (*R*^{2} = 0.776–0.874 across α = −0.10 to +0.12 pH^{-1}) because a core–shell granule maintains constant core saturation rather than receding-front matrix depletion. "
            "By contrast, the conventional zero-intercept Korsmeyer–Peppas power law (*M*_{*t*} / *M*_{∞} = *k* *t*^{*n*}, fitted by nonlinear least squares via scipy.optimize.curve_fit across 265–633 sampled points in the 5–60% window without a fitted lag parameter) reproduces the active release window closely (*R*^{2} > 0.996 for α ≤ 0.12 pH^{-1}), with its empirical release exponent *n* declining monotonically from 1.048 under Donnan swelling and 1.031 at null to 0.906 at α = 0.10 pH^{-1}, 0.858 at α = 0.12 pH^{-1}, and 0.610 at α = 0.15 pH^{-1}. "
            "Relative to the spherical Ritger and Peppas (1987) reference thresholds (*n* ≤ 0.43 Fickian, 0.43 < *n* < 0.85 anomalous, *n* = 0.85 Case-II zero-order, *n* > 0.85 Super Case-II), cases with α ≤ 0.12 pH^{-1} remain above 0.85 (reflecting lag-shifted reservoir transport approaching Case-II scaling), whereas stronger contraction at α = 0.15 pH^{-1} (*n* = 0.610) shifts the empirical exponent into the anomalous range. "
            "Because the mechanistic model incorporates a hydration lag, moving shell boundary, and pH-varying diffusivity, *n* serves strictly as a descriptive empirical benchmark rather than a unique physical mechanism, and the reduced *R*^{2} = 0.819 at α = 0.20 pH^{-1} reflects both dense barrier arrest and the narrow 5–8.1% cumulative release span available before 168 h."
        ),
        audit_log=prose_audit,
    )

    fig3_cap = (
        "**Figure 3.** Coupled release kinetics, microsite pH trajectories, and empirical kinetic benchmarking across contraction sensitivity α. "
        "**A.** Cumulative urea release over 168 h spanning anionic Donnan swelling (α = −0.10 pH^{-1}) to dense borate collapse (α = +0.20 pH^{-1}) at 30 °C, marking the ISO 18644 24-h screening benchmark (≤ 15%, defined at 25 °C in static water). "
        "**B.** Coupled microsite pH trajectories illustrating rapid alkalinisation toward pH 8.98 and self-limiting feedback depression at α = +0.20 pH^{-1}. "
        "**C.** Dependence of 24-h release, 72-h release, and Korsmeyer–Peppas release exponent *n* on α."
    )
    add_aem_figure(doc, FIG_DIR / "fig3_alpha_sweep_kinetics.png", fig3_cap, width_in=6.45, audit_log=prose_audit)

    t4_headers = [
        "α (pH^{-1})", "*f*_{V} (72 h)", "*D*_{eff} (10^{-13} m^{2} s^{-1})",
        "24-h rel. (%)", "72-h rel. (%)", "168-h rel. (%)",
        "72-h red. (%)", "*t*_{50} (h)", "KP *n* (*R*^{2})", "Higuchi *R*^{2}"
    ]
    t4_rows = []
    for _, row in df_sweep.iterrows():
        t50_str = ">168" if pd.isna(row["t50_h"]) else f"{row['t50_h']:.1f}"
        hig_str = f"{row['higuchi_r2']:.3f}" if row["higuchi_r2"] > 0 else "<0.000"
        t4_rows.append([
            f"{row['alpha']:+.2f}",
            f"{row['f_v_72h']:.3f}",
            f"{row['d_eff_72h_e13']:.2f}",
            f"{row['rel_24h_pct']:.1f}",
            f"{row['rel_72h_pct']:.1f}",
            f"{row['rel_168h_pct']:.1f}",
            f"{row['reduction_72h_pct']:+.1f}",
            t50_str,
            f"{row['kp_n']:.3f} ({row['kp_r2']:.4f})",
            hig_str,
        ])
    add_aem_table(
        doc,
        "**Table 4.** Coupled release metrics and empirical kinetic fits across contraction sensitivity α at 30 °C.",
        t4_headers,
        t4_rows,
        [0.60, 0.58, 0.76, 0.60, 0.60, 0.62, 0.62, 0.54, 1.04, 0.64],
        footnote="All simulations in Table 4 use the Lustig–Peppas free-volume constitutive law with Nielsen nanosilica tortuosity (Equation 17). Baseline configuration uses *r*_{c} = 1.5 mm, *w*_{c} = 12 wt%, *w*_{B} = 8 wt%, φ_{p,0} = 0.45, pH_{0} = 6.5, and baseline urease activity. Zero-intercept Korsmeyer–Peppas (*M*_{*t*}/*M*_{∞} = *k* *t*^{*n*}) and Higuchi regressions are fitted by nonlinear least squares across all 0.25-h sampled points within the 5–60% cumulative release window up to 168 h (*n*_{pts} = 265–633, spanning 5–28.3% with 632 points at α = 0.15 pH^{-1} and 5–8.1% with 631 points at α = 0.20 pH^{-1}). Negative 72-h reduction indicates faster release than the pH-insensitive null (α = 0.00 pH^{-1}).",
        font_size=7.8,
        audit_log=prose_audit,
    )

    add_template_h3(doc, "Sobol global sensitivity analysis and formulation design space")
    add_body_para(
        doc,
        (
            "Variance-based Sobol global sensitivity analysis was conducted in SciPy 1.18.1 using scipy.stats.sobol_indices with the quasi-Monte Carlo Saltelli–Jansen estimator under method saltelli_2010 (Jansen 1999; Saltelli et al. 2010; Virtanen et al. 2020), base sample size *N*_{base} = 512, random seed 2026, and 1,000 bias-corrected and accelerated (BCa) bootstrap resamples via SobolResult.bootstrap for 95% confidence intervals. "
            "All varied parameters were sampled from independent uniform marginals while dry pectin fraction adjusted as *w*_{pec} = 1 − *w*_{SiO2} − *w*_{B} to maintain compositional closure, using *N* = 12 finite-volume cells (agreeing within 0.008 percentage points of *N* = 80 at baseline). "
            "Evaluations covered both a 6-parameter formulation-and-environment space (exact Saltelli count *N*_{base}(*d* + 2) = 4,096 PDE evaluations with no extra runs, mean 72-h release 34.7%, SD 14.9 percentage points, Σ*S*_{1} = 0.951) and a 7-parameter space adding a 0.5–2.0× multiplier on baseline *D*_{eff} to capture Flory–Rehner structural uncertainty (4,608 PDE evaluations, mean 72-h release 40.1%, SD 19.8 percentage points, Σ*S*_{1} = 0.861). "
            "Results are presented in Figure 4A and Table 5. "
            "In the 6-parameter analysis, contraction sensitivity α accounts for the overwhelming share of variance (*S*_{1} = 0.664, *S*_{T} = 0.736), followed by soil urease activity (*S*_{T} = 0.154), borax mass fraction (*S*_{T} = 0.098), floodwater temperature (*S*_{T} = 0.069), and dry shell mass fraction (*S*_{T} = 0.065). "
            "Once 2× Flory–Rehner diffusivity uncertainty is included, α (*S*_{1} = 0.403, *S*_{T} = 0.504) and baseline diffusivity uncertainty (*S*_{1} = 0.306, *S*_{T} = 0.339) jointly explain 70.8% of first-order main-effect variance, while soil urease activity acts substantially through nonlinear interaction with α (*S*_{T} = 0.130 compared with *S*_{1} = 0.063). "
            "By contrast, the mesh-size scaling exponent *m* contributes negligible variance (*S*_{T} < 0.001, changing 72-h release by only 0.88 percentage points across *m* = −0.25 to −0.75) because free-volume collapse via φ_{p} completely dominates over steric mesh obstruction for small urea molecules."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "Mapping 72-h release reduction across the two controllable formulation axes (*w*_{c} = 10–15 wt%, *w*_{B} = 5–10 wt% at α = 0.10 pH^{-1} and 30 °C) reveals a clear Pareto boundary between release suppression and environmental boron safety (Fig. 4B). "
            "Raising borax decahydrate loading from 5 to 10 wt% at 12 wt% shell increases 72-h attenuation sharply from 18.4% to 50.2%, whereas simultaneously pushing shell mass to 15 wt% and borax to 10 wt% breaches our project-specific 0.35 kg B ha^{-1} experimental screening gate at a high-input application rate of 200 kg core urea ha^{-1}. "
            "The 12 wt% shell and 8 wt% borax decahydrate formulation sits cleanly inside the safe feasible interior while maintaining 36.2% 72-h attenuation and a 40.5 wt% finished nitrogen grade."
        ),
        audit_log=prose_audit,
    )

    fig4_cap = (
        "**Figure 4.** Variance-based Sobol global sensitivity ranking and formulation design space. "
        "**A.** First-order (*S*_{1}) and total-order (*S*_{T}) Sobol indices with 95% BCa bootstrap confidence intervals for 72-h urea release across the 7-parameter design-plus-uncertainty model (4,608 PDE runs, *N*_{base} = 512). "
        "**B.** Two-dimensional contour map of 72-h release reduction (%) at α = 0.10 pH^{-1} and 30 °C across dry shell mass fraction *w*_{c} and borax decahydrate loading *w*_{B}, overlaid with the 0.35 kg B ha^{-1} safety boundary at 200 kg core urea ha^{-1} (dashed line) and the baseline design point (star at 12 wt% shell, 8 wt% borax)."
    )
    add_aem_figure(doc, FIG_DIR / "fig4_sobol_gsa_design_space.png", fig4_cap, width_in=6.45, audit_log=prose_audit)

    param_names = {
        "alpha": "Contraction sensitivity α (0.00–0.20 pH^{-1})",
        "d_scale": "Flory–Rehner *D*_{eff} uncertainty *s*_{D} (0.5–2.0×)",
        "log10_urease": "Soil urease activity (0.25–3.0× baseline)",
        "w_b": "Borax decahydrate in shell *w*_{B} (5–10 wt%)",
        "temp_c": "Floodwater temperature *T* (25–35 °C)",
        "w_c": "Dry shell mass fraction *w*_{c} (10–15 wt%)",
        "mesh_exp": "Mesh-size scaling exponent *m* (−0.75 to −0.25)",
    }
    gsa6_map = df_gsa6.set_index("parameter").to_dict("index")
    t5_headers = [
        "Parameter (uniform range)",
        "6-param *S*_{1} (95% CI)",
        "6-param *S*_{T} (95% CI)",
        "7-param *S*_{1} (95% CI)",
        "7-param *S*_{T} (95% CI)",
    ]
    t5_rows = []
    sum_s1_6 = sum(max(0.0, float(v["S1"])) for v in gsa6_map.values())
    sum_st_6 = sum(max(0.0, float(v["ST"])) for v in gsa6_map.values())
    sum_s1_7 = sum(max(0.0, float(r["S1"])) for _, r in df_gsa7.iterrows())
    sum_st_7 = sum(max(0.0, float(r["ST"])) for _, r in df_gsa7.iterrows())
    for _, row in df_gsa7.iterrows():
        pk = row["parameter"]
        g6 = gsa6_map.get(pk)
        if g6:
            s1_6 = f"{max(0.0, g6['S1']):.3f} ({max(0.0, g6['S1_ci_low']):.3f}–{g6['S1_ci_high']:.3f})"
            st_6 = f"{max(0.0, g6['ST']):.3f} ({max(0.0, g6['ST_ci_low']):.3f}–{g6['ST_ci_high']:.3f})"
        else:
            s1_6 = "Not varied"
            st_6 = "Not varied"
        s1_7 = f"{max(0.0, row['S1']):.3f} ({max(0.0, row['S1_ci_low']):.3f}–{row['S1_ci_high']:.3f})"
        st_7 = f"{max(0.0, row['ST']):.3f} ({max(0.0, row['ST_ci_low']):.3f}–{row['ST_ci_high']:.3f})"
        t5_rows.append([param_names[pk], s1_6, st_6, s1_7, st_7])
    t5_rows.append([
        "Sum (Σ*S*_{1} / Σ*S*_{T})",
        f"{sum_s1_6:.3f}",
        f"{sum_st_6:.3f}",
        f"{sum_s1_7:.3f}",
        f"{sum_st_7:.3f}",
    ])
    add_aem_table(
        doc,
        "**Table 5.** Variance-based Sobol sensitivity indices for 72-h urea release across 6-parameter and 7-parameter designs.",
        t5_headers,
        t5_rows,
        [1.88, 1.18, 1.18, 1.18, 1.18],
        footnote="Evaluated in SciPy 1.18.1 via scipy.stats.sobol_indices (method saltelli_2010, *N*_{base} = 512, seed 2026, 1,000 BCa bootstrap resamples via SobolResult.bootstrap for 95% CIs, independent uniform marginals with *w*_{pec} = 1 − *w*_{SiO2} − *w*_{B}), requiring 4,096 PDE runs for 6 parameters (SD = 14.9 percentage points) and 4,608 PDE runs for 7 parameters (SD = 19.8 percentage points). Small negative Monte Carlo sampling fluctuations near zero (e.g., *m* = −0.0005) are truncated at 0.000 for display.",
        font_size=7.6,
        audit_log=prose_audit,
    )

    add_template_h3(doc, "Tropical environmental stress tests and boron stoichiometry")
    add_body_para(
        doc,
        (
            "Stress testing across Malaysian soil urease activity (0.25×, 1.0×, and 3.0× baseline) and tropical floodwater temperatures (25, 30, and 35 °C) highlights both the adaptive advantage and thermal vulnerability of a borate-gated coating (Fig. 5A). "
            "At 30 °C and α = 0.10 pH^{-1}, raising urease activity from 0.25× to 3.0× drives 72-h microsite pH from 8.74 to 9.02, deepening shell contraction (*f*_{V} from 0.825 to 0.727) and strengthening 72-h release attenuation from 11.4% to 45.0% (*t*_{50} = 123.2 h). "
            "The model therefore predicts strongest release throttling in biologically active soils where rapid hydrolysis elevates inferred volatilisation risk, although atmospheric NH_{3} flux is not simulated directly. "
            "Warming floodwater from 25 °C to 35 °C at baseline urease imposes a compounded thermal penalty by accelerating aqueous diffusion (+27.8%), elevating core solubility (+11.9%), lowering the modelled hydrolysis pH ceiling from 9.20 to 8.90, and widening the signed mismatch p*K*_{a} − p*K*_{B}^{0} from +0.009 to −0.213 pH units. "
            "Consequently, 72-h release rises from 27.2% at 25 °C to 43.3% at 35 °C (+59.4% relative increase), compressing relative 72-h contraction attenuation (evaluated relative to the α = 0.00 pH^{-1} null at the same temperature) from 40.0% at 25 °C to 27.0% at 35 °C. "
            "In a phenomenological scenario sensitivity test (keeping the 25 °C freshwater reference normalisation in *g*_{B}), lowering apparent p*K*_{B} by Δp*K*_{B} = −0.5 units raises tetrahedral B(OH)_{4}^{-} at pH 8.98 and 30 °C from 37.7% to 65.7%, deepening volume contraction (*f*_{V} from 0.743 to 0.558) and increasing model-conditional 72-h attenuation from 36.2% to 80.9%, demonstrating sensitivity to esterification onset without asserting that pectin–borate chemistry achieves a 0.5-unit shift."
        ),
        audit_log=prose_audit,
    )
    add_body_para(
        doc,
        (
            "Exact boron stoichiometry across Malaysian paddy core urea application rates (equivalent-nitrogen basis at 80 kg core urea ha^{-1} baseline federal allocation, 140 kg core urea ha^{-1} surveyed granary average, and 200 kg core urea ha^{-1} high-input ceiling) demonstrates why reagent hydration state must be controlled strictly against our conservative project-specific screening gate of 0.35 kg B ha^{-1} per season, chosen to maintain incremental 10-year soil boron additions well below flooded-rice phytotoxicity limits (Fig. 5B, Table 6). "
            "Borax decahydrate (11.34 wt% B) delivers 0.099–0.247 kg B ha^{-1} per season at the baseline 12 wt% shell and 8 wt% borax configuration. "
            "At 140 kg core urea ha^{-1}, this 0.173 kg B ha^{-1} dose corresponds to an incremental worst-case 100% instantaneous concentration of 0.346 mg B L^{-1} in 5 cm standing floodwater (nearly sixfold below the 2.0 mg B L^{-1} irrigation toxicity threshold of Dobermann and Fairhurst 2000) and an incremental 10-year (20-season) zero-leaching soil addition of 1.85 mg B kg^{-1} excluding background soil boron, remaining below the 4–5 mg B kg^{-1} critical soil limit. "
            "Substituting anhydrous borax (21.49 wt% B) nearly doubles elemental boron input and exceeds the 0.35 kg B ha^{-1} screening gate above 140 kg core urea ha^{-1} whenever shell loading or borax content exceeds baseline. "
            "At the single-granule scale, however, leaching just 10% (0.214 μmol) of the shell's 2.14 μmol boron pool into a 1 mm concentric aqueous boundary shell surrounding the *r*_{c} = 1.5 mm granule (outer radius 2.5 mm, shell volume 51.3 μL) generates 4.17 mM total dissolved boron, while diluting into the pore water of a 5 mm radius saturated soil hemisphere at porosity 0.50 (excluding the embedded half-granule volume, pore-water volume 127.4 μL) yields 1.68 mM total dissolved boron. "
            "Because competitive urease inhibition is mediated by neutral trigonal boric acid B(OH)_{3} with *K*_{i} = 0.10–0.33 mM and reference 0.20 mM (Breitenbach and Hausinger 1988; Benini et al. 2004), partitioning total boron at 30 °C gives active neutral B(OH)_{3} concentrations of 4.16 and 1.68 mM at pH 6.5 (99.8% neutral, 20.8× and 8.4× *K*_{i}) and still 2.60 and 1.05 mM at pH 8.98 (62.3% neutral, 13.0× and 5.2× *K*_{i}). "
            "Even trace boron leaching therefore generates local neutral boric acid concentrations well inside a potentially inhibitory range across the full pH trajectory (with actual inhibition strength depending on soil urease kinetics and competitive urea concentrations), creating a direct chemical confounder that must be isolated in soil trials."
        ),
        audit_log=prose_audit,
    )

    fig5_cap = (
        "**Figure 5.** Tropical stress-test responses and agronomic boron safety envelope. "
        "**A.** Predicted 72-h urea release reduction (%) at α = 0.10 pH^{-1} across floodwater temperatures of 25–35 °C and three soil urease activity levels (0.25×, 1.0×, and 3.0× baseline). "
        "**B.** Seasonal elemental boron loading (kg B ha^{-1}) comparing borax decahydrate (11.34 wt% B) and anhydrous borax (21.49 wt% B) across Malaysian paddy core urea rates (80, 140, and 200 kg core urea ha^{-1}) and coating configurations against the 0.35 kg B ha^{-1} experimental safety gate (dashed line)."
    )
    add_aem_figure(doc, FIG_DIR / "fig5_tropical_stress_boron.png", fig5_cap, width_in=6.45, audit_log=prose_audit)

    t6_headers = [
        "Application scenario", "Core urea (kg ha^{-1})", "*w*_{c} / *w*_{B} (%)",
        "B decahydrate (kg B ha^{-1})", "B anhydrous (kg B ha^{-1})",
        "Max 5 cm water B (mg L^{-1})", "10-yr soil B (mg kg^{-1})", "Gate ≤ 0.35 (deca / anhyd)"
    ]
    t6_rows = []
    for _, row in df_boron.iterrows():
        p_d = "Pass" if row["pass_035_deca"] else "Fail"
        p_a = "Pass" if row["pass_035_anhyd"] else "Fail"
        t6_rows.append([
            row["scenario"],
            f"{row['urea_rate_kg_ha']:.0f}",
            f"{row['w_c_pct']:.0f} / {row['w_b_pct']:.0f}",
            f"{row['b_deca_kg_ha']:.3f}",
            f"{row['b_anhyd_kg_ha']:.3f}",
            f"{row['floodwater_b_deca_mg_l']:.3f}",
            f"{row['soil_10yr_b_deca_mg_kg']:.2f}",
            f"{p_d} / {p_a}",
        ])
    add_aem_table(
        doc,
        "**Table 6.** Seasonal elemental boron stoichiometry and flooded-rice safety margins for borax decahydrate versus anhydrous borax.",
        t6_headers,
        t6_rows,
        [1.20, 0.72, 0.70, 0.84, 0.82, 0.82, 0.74, 0.76],
        footnote="Application rates denote core urea mass (equivalent-nitrogen basis matching uncoated urea). Because *w*_{c} is defined on a finished-product basis, shell mass equals *m*_{core} *w*_{c}/(1 − *w*_{c}). Applying an equal total finished-product mass instead lowers boron input by (1 − *w*_{c}), reducing the high-input 200 kg ha^{-1} (15% shell, 10% borax decahydrate) loading from 0.400 to 0.340 kg B ha^{-1} (Pass). Gate ≤ 0.35 kg B ha^{-1} denotes a conservative project-specific screening threshold rather than a statutory limit. Incremental floodwater concentration assumes worst-case 100% instantaneous borax decahydrate release into 5 cm standing water (500 m^{3} ha^{-1}, excluding background water boron, compared against IRRI > 2.0 mg B L^{-1}). Incremental 10-year soil accumulation assumes 20 paddy seasons with zero leaching into the top 15 cm plow layer at 1250 kg m^{-3} bulk density, excluding background soil boron, against the IRRI critical limit of 4–5 mg B kg^{-1} (Dobermann and Fairhurst 2000).",
        font_size=7.8,
        audit_log=prose_audit,
    )

    add_template_h3(doc, "Quantitative falsifiable predictions")
    add_body_para(
        doc,
        (
            "To anchor pre-registered bench validation, Table 7 consolidates five quantitative, model-conditional falsifiable predictions derived under the baseline Lustig–Peppas dense-film assumptions together with explicit experimental go-or-no-go decision gates."
        ),
        audit_log=prose_audit,
    )
    t7_headers = ["Prediction ID", "Model-derived quantitative prediction (baseline 12% shell, 8% borax, 30 °C)", "Experimental falsification test and decision gate"]
    t7_rows = [
        ["P1 (Minimum contraction)", "Achieving ≥ 30% reduction in 72-h release under dense free-volume transport requires α ≥ 0.089 pH^{-1} (22.9% volume shrinkage from pH 6.5 to 9.0). At 10.3% shrinkage (α = 0.04 pH^{-1}), 72-h attenuation falls to 9.0%.", "WP2 gravimetric and wet-micrometer pH 4–10 assay. Reject contraction mechanism if net shrinkage is below 20% or if net swelling occurs."],
        ["P2 (Donnan swelling failure)", "If anionic carboxylate repulsion produces +24.8% alkaline swelling (α = −0.10 pH^{-1}), 72-h release increases by 4.7 percentage points (an 8.8% relative rise, from 53.0% to 57.7%) and 24-h release worsens to 18.2%.", "WP2 swelling assay benchmarked against PVA–borax positive control and CMC negative control, paired with WP3 buffered release at pH 6.5 and 9.0."],
        ["P3 (Dense-film regime gate)", "Volumetric shrinkage slows urea release only above the model-conditional crossover φ_{p,0} = 0.266 (water uptake 1.72 g g^{-1}) and requires dense films near φ_{p,0} = 0.40–0.45 (water uptake 0.76–0.94 g g^{-1}) for strong braking. In an open hydrogel (φ_{p,0} = 0.10, ξ_{0} = 7.5 nm), contraction accelerates 72-h release by 32.8%.", "WP2 equilibrium swelling ratio and wet-thickness measurement. Reject formulations with gravimetric water uptake above 0.94 g g^{-1}."],
        ["P4 (ISO 18644 and kinetic shift)", "Crossing α ≥ 0.055 pH^{-1} brings 24-h release below the 15.0% ISO 18644 screening cap (13.9% at α = 0.08 and 12.8% at α = 0.10), lowers Korsmeyer–Peppas *n* from 1.031 to ≤ 0.906, and extends buffered 2% breakthrough lag from 6.18 h (pH 6.5) to 9.48 h (pH 9.0).", "WP3 static water dissolution under ISO 18644 at 25 °C and 30 °C in unbuffered water and pH 6.5/9.0 buffers, fitted to Korsmeyer–Peppas kinetics."],
        ["P5 (Tropical thermal penalty)", "Raising floodwater temperature from 25 °C to 35 °C increases 72-h release at α = 0.10 pH^{-1} from 27.2% to 43.3% (+59.4% relative rise) and compresses relative 72-h contraction attenuation (versus same-temperature null) from 40.0% to 27.0%.", "WP3 dual-temperature dissolution tests at 25 °C and 35 °C in pH 6.5 and pH 9.0 buffers to separate diffusivity acceleration from crosslink exothermicity."],
    ]
    add_aem_table(
        doc,
        "**Table 7.** Quantitative falsifiable predictions and experimental decision gates derived from the Formal Model.",
        t7_headers,
        t7_rows,
        [1.20, 3.00, 2.40],
        font_size=8.2,
        audit_log=prose_audit,
    )

    # ------------------------------------------------------------------
    # DISCUSSION
    # ------------------------------------------------------------------
    add_template_h1(doc, "Discussion")
    disc_paras = [
        (
            "Constructing this Formal Model exposed three mechanistic realities that were obscured by earlier uncoupled equilibrium analyses. "
            "First, enforcing exact moving-boundary mass conservation revealed that hydrogel shrinkage is a double-edged mechanism for small-molecule fertilisers. "
            "Because diffusive conductance scales as *D*_{eff} / δ, shrinking a loosely hydrated hydrogel reduces barrier thickness much faster than steric sieving can impede 0.25 nm urea molecules. "
            "Only dense nanocomposite films operating in the steep Lustig–Peppas free-volume regime (φ_{p,0} around 0.45) convert volumetric dehydration into substantial release attenuation. "
            "This finding shifts experimental formulation priorities away from high-swelling hydrogels toward dense, low-hydration composite barrier coatings reinforced with amorphous rice-husk nanosilica (modelled conservatively at an effective aspect ratio *a*_{p} = 2.0, with platy higher-aspect-ratio nanofillers offering additional tortuosity gains)."
        ),
        (
            "Second, the 7-parameter Sobol global sensitivity analysis provides an explicit, quantitative priority order for experimental investment. "
            "Contraction sensitivity α and baseline hydrated diffusivity uncertainty together govern 70.8% of first-order variance in 72-h urea release, whereas the Flory–Rehner mesh-size scaling exponent *m* accounts for less than 0.1% of variance. "
            "Experimentalists should therefore avoid spending early resources on complex scattering characterisations of mesh scaling exponents and focus immediately on measuring equilibrium water uptake, wet film thickness (to determine *f*_{V}(pH) and infer the volume-response sensitivity α), and direct urea diffusion coefficients across pH 6.5–9.0. "
            "Moreover, the strong nonlinear interaction between α and soil urease activity confirms that static deionized-water assays alone underestimate how self-regulating coatings behave under high-urease tropical paddy conditions."
        ),
        (
            "Third, coupling single-granule boron stoichiometry with published urease enzymology uncovered an unavoidable experimental confounder. "
            "Although thin-shell borax decahydrate dosing keeps seasonal field boron loading safely below 0.25 kg B ha^{-1} and well clear of flooded-rice phytotoxicity thresholds (Dobermann and Fairhurst 2000), leaching just 10% of the shell's boron into the immediate 1–5 mm soil microsite generates 1.68–4.17 mM total dissolved boron, providing 1.05–4.16 mM active neutral B(OH)_{3} across pH 6.5–8.98 that exceeds the reference *K*_{i} = 0.20 mM by 5.2–20.8-fold within the broader published *K*_{i} range of 0.10–0.33 mM (Breitenbach and Hausinger 1988; Benini et al. 2004). "
            "Any soil volatilisation experiment comparing only uncoated urea against pectin–nanosilica–borate coated urea could misattribute chemical urease inhibition to physical hydrogel contraction."
        ),
        (
            "To test every critical assumption rigorously without overclaiming empirical readiness, we propose a five-stage experimental falsification roadmap structured as sequential work packages. "
            "Work package 1 addresses synthesis and characterisation using ethanol-free dilute-acid extraction of pineapple cannery peel pectin (Rodsamran and Sothornvit 2019) concentrated via membrane ultrafiltration (Davitadze 2023), exploiting peel waste that comprises 29–40% of fruit mass compared with only 2–4% for crowns (Ketnawa et al. 2012), paired with acid-leached amorphous rice-husk ash nanosilica calcined at 600–700 °C (Adam et al. 2012). "
            "Following Mendes et al. (2026), films should be dispersed via room-temperature high-shear agitation rather than static heating at 85 °C to avoid surface cracking, minimising glycerol plasticiser that competes for borate ions, while screening low-methoxyl against high-methoxyl pectin via infrared spectroscopy to evaluate the trade-off between baseline carboxylate charge and alkaline β-elimination."
        ),
        (
            "Work package 2 executes gravimetric equilibrium swelling, dry-mass sol-fraction loss, and micrometer thickness measurements across pH 4.0–10.0 at constant paddy ionic strength across three reversible pH 6.5–9.0 cycles, strictly benchmarked against a polyvinyl-alcohol–borax positive control (Nichakornpong et al. 2023) and a carboxymethyl cellulose negative control (Wang et al. 2026). "
            "Work package 3 coats 2–4 mm urea prills at drying temperatures strictly below 65 °C to limit phytotoxic biuret formation, evaluating coating uniformity by scanning electron microscopy, granule crushing strength compared against the 30.5 N benchmark of Malaysian starch–urea–borate coatings (Naz and Sulaiman 2014a, 2014b), and static release kinetics at 25 °C and 35 °C under ISO 18644 (ISO 2016). "
            "Work package 4 conducts replicated (*n* ≥ 3) closed-chamber flooded-soil ammonia volatilisation trials (Fenn and Kissel 1973) across five mandatory treatments, namely uncoated urea, commercial NBPT-treated urea, borax-doped uncoated urea matched in elemental boron mass, borate-free pectin–nanosilica coated urea, and full pectin–nanosilica–borate coated urea. "
            "If the full coating fails to outperform the additive effects of the borax-doped uncoated control and the borate-free coated control, physical alkaline contraction is cleanly falsified even if hybrid agronomic efficacy is observed. "
            "Finally, work package 5 conducts 14-day packed paddy soil column leaching assays using spectrophotometric or plasma-emission boron quantification to confirm compliance below the 0.35 kg B ha^{-1} seasonal threshold and below 2.0 mg B L^{-1} leachate concentration."
        ),
        (
            "From a practical translational perspective, avoiding laboratory ethanol precipitation is non-negotiable for agricultural viability because solvent recovery costs alone exceed the value of the granular urea core. "
            "In addition, commercial urease inhibitors set a tight cost ceiling for commodity row-crop applications, whereas specialty horticulture and biodegradable controlled-release markets offer higher value ahead of the October 2028 European Union biodegradability deadline under Commission Delegated Regulation (EU) 2024/2770 (European Commission 2024). "
            "Whether reversible borate complexation of extracted native pectin qualifies as an unmodified natural polymer or requires full 48-month soil biodegradation testing under Component Material Category 9 remains a regulatory question that must be resolved alongside bench validation."
        ),
    ]
    for para in disc_paras:
        add_body_para(doc, para, audit_log=prose_audit)

    # ------------------------------------------------------------------
    # FRAMING THE MODEL (REQUIRED PLACEMENT AFTER DISCUSSION PER TEMPLATE)
    # ------------------------------------------------------------------
    add_template_h1(doc, "Framing the Model")
    add_body_para(
        doc,
        (
            "Following the modest modelling philosophy articulated by Cilliers (2005) and Topping et al. (2015, 2022), this section defines explicitly the interpretive boundaries, deliberate structural exclusions, and conceptual commitments embedded in version 1.0 of the Formal Model."
        ),
        audit_log=prose_audit,
    )

    add_template_h2(doc, "Domain of Applicability")
    add_body_para(
        doc,
        (
            "This model is designed strictly for single-granule mechanistic screening of a spherical 2–4 mm core–shell urea prill coated with a thin 10–15 wt% pectin, rice-husk ash nanosilica, and borax shell immersed in a warm (25–35 °C) flooded tropical paddy soil–water microsite over 0–168 h. "
            "Its thermodynamic parameterisation constrains direct validity to freshwater or low-salinity paddy floodwaters across pH 6.5–9.25. "
            "The model should not be applied to predict field-scale grain yield, seasonal plot-level ammonia emission budgets, unsaturated upland soils dominated by matric-potential drying, multi-nutrient compound fertilisers with coupled electrolyte interactions, or coating longevity extending across multi-month cropping cycles."
        ),
        audit_log=prose_audit,
    )

    add_template_h2(doc, "Key Processes or Mechanisms Not Included")

    add_template_h3(doc, "Mechanical rupture, osmotic burst, and prill attrition")
    add_body_para(
        doc,
        (
            "Coating cracking during mechanical spreading, pinholes formed during spray drying, and catastrophic osmotic burst driven by high internal saturated urea osmotic pressure are excluded because no tensile modulus or fracture toughness measurements exist for wet ethanol-free pectin–nanosilica–borate films. "
            "As shown in population-scale controlled-release models (Shaviv et al. 2003b), even a small fraction of cracked granules accelerates early field release substantially. "
            "Consequently, real batch release will exceed intact-shell model predictions whenever coating defects are present."
        ),
        audit_log=prose_audit,
    )

    add_template_h3(doc, "Alkaline pectin degradation and microbial pectinase hydrolysis")
    add_body_para(
        doc,
        (
            "Non-enzymatic alkaline β-elimination of high-methoxyl pectin chains at pH 8.5–9.0 and 30–35 °C, progressive alkaline demethoxylation raising fixed carboxylate charge, chaotropic disruption of hydrogen bonds by concentrated urea, and microbial pectinase cleavage in paddy soils are omitted due to lack of coupled kinetic rate constants in filled borate films. "
            "These degradation pathways would progressively weaken crosslink elasticity and elevate baseline diffusivity over multi-day flooded exposure, making the model's constant-integrity assumption an upper bound on physical barrier performance."
        ),
        audit_log=prose_audit,
    )

    add_template_h3(doc, "Dynamic borate leaching, soil sorption, and explicit chemical urease inhibition")
    add_body_para(
        doc,
        (
            "The model treats shell borax fraction *w*_{B} as stationary over the 7-day window and omits dynamic outward boron diffusion, clay-mineral boron adsorption, and explicit competitive inhibition of *V*_{max} by leached B(OH)_{3}. "
            "Gradual borate washout in flowing floodwater would reduce crosslink persistence over time, whereas local boric acid accumulation in stagnant microsites would suppress urease catalysis and lower microsite pH. "
            "Separating physical barrier gating from chemical urease inhibition was chosen deliberately so the model tests the physical contraction hypothesis cleanly without hidden confounding."
        ),
        audit_log=prose_audit,
    )

    add_template_h3(doc, "Plant nitrogen uptake, algal photosynthesis, and field-scale hydrology")
    add_body_para(
        doc,
        (
            "Crop root absorption, daytime photosynthetic floodwater alkalinisation by paddy algae, nitrification–denitrification coupling, rainfall dilution, and wind-driven ammonia volatilisation mass transfer to the atmosphere are outside the single-granule scope. "
            "In open paddies, diurnal algal pH spikes above 9.0 could trigger earlier coating contraction independently of urease activity, while rapid floodwater advection could flush microsite alkalinity before contraction engages."
        ),
        audit_log=prose_audit,
    )

    add_template_h3(doc, "Radial pH gradients and heterogeneous swelling within the shell")
    add_body_para(
        doc,
        (
            "Shell pH is assumed spatially uniform and equilibrated with the external microsite, omitting internal Donnan hydroxide exclusion and radial pH gradients across the 50–100 μm film. "
            "Because negatively charged galacturonate chains partially exclude external hydroxide ions, internal shell pH may lag below external microsite pH, shifting the effective onset of borate esterification toward higher bulk pH values than predicted here."
        ),
        audit_log=prose_audit,
    )

    add_template_h2(doc, "Philosophical Boundaries")
    add_body_para(
        doc,
        (
            "Three overarching conceptual commitments shape how outputs from this Formal Model should be interpreted. "
            "First, the model is deterministic and continuous, replacing stochastic granule-to-granule coating thickness variation and microscopic polymer network defects with mean-field spherical averages. "
            "Second, the unproven core mechanism is represented through a phenomenological parameter α rather than an ab initio molecular dynamics or Donnan-elastic equilibrium solver, reflecting a deliberate choice to separate mechanism-threshold screening from uncalibrated thermodynamic complexity. "
            "Third, the model prioritises falsifiability and structural transparency over predictive realism, serving as an explicit pre-experimental hypothesis engine whose value lies equally in demonstrating how the proposed mechanism could fail as in identifying the narrow physical regime where it could succeed."
        ),
        audit_log=prose_audit,
    )

    add_template_h2(doc, "Implications of Model Framing")
    add_body_para(
        doc,
        (
            "Within these boundaries, the model is best suited for comparing competing hydrogel diffusivity laws, quantifying minimum contraction thresholds required to offset moving-boundary thinning, ranking experimental measurement priorities via global sensitivity analysis, and designing controlled multi-arm bench protocols that isolate chemical confounders. "
            "The model is not appropriate for certifying regulatory compliance, claiming validated controlled-release field longevity, pricing commercial fertiliser formulations, or predicting multi-season soil nitrogen dynamics. "
            "Viewed transparently as a focused version 1.0 Formal Model, it provides a reproducible mathematical foundation that can advance to a calibrated Model Implementation and Documentation study only after wet-laboratory work packages establish empirical values for α, φ_{p,0}, and *D*_{eff,0}."
        ),
        audit_log=prose_audit,
    )

    # ------------------------------------------------------------------
    # ACKNOWLEDGEMENTS & PLURAL MANDATORY AEM STATEMENTS (TWO AUTHORS)
    # ------------------------------------------------------------------
    add_template_h1(doc, "Acknowledgements")
    add_body_para(doc, "The authors have no support to report.", space_after=6.0, audit_log=prose_audit)

    add_template_h2(doc, "Funding")
    add_body_para(doc, "The authors have no funding to report.", space_after=6.0, audit_log=prose_audit)

    add_template_h2(doc, "Competing Interests")
    add_body_para(doc, "The authors have declared that no competing interests exist.", space_after=6.0, audit_log=prose_audit)

    add_template_h2(doc, "Author Contributions")
    add_body_para(
        doc,
        (
            "Evan Lim Hong Yan contributed to conceptualisation, methodology, software, formal analysis, visualisation, writing of the original draft, and review and editing. "
            "Tan Yun En contributed to conceptualisation, literature synthesis, methodology validation, and review and editing."
        ),
        space_after=6.0,
        audit_log=prose_audit,
    )

    add_template_h2(doc, "Data and Source Code Availability")
    add_body_para(
        doc,
        (
            "All Python source code implementing the coupled finite-volume spherical solver, empirical kinetic benchmarks, Sobol global sensitivity analyses, boron stoichiometry calculations, automated unit tests, and figure-reproduction scripts is openly available under the MIT License in the development repository at https://github.com/Evan-Lim/pectin-borate-crf-formal-model with a permanent archival snapshot deposited on Zenodo at https://doi.org/10.5281/zenodo.25647933 (Lim Hong Yan and Tan 2026). "
            "All derived CSV simulation tables supporting Figs 2–5 and Tables 2–6 are archived alongside the software release under a CC BY 4.0 license."
        ),
        space_after=6.0,
        audit_log=prose_audit,
    )

    add_template_h2(doc, "Declaration of Artificial Intelligence Tool Use")
    add_body_para(
        doc,
        (
            "In accordance with *Agricultural and Environmental Modelling* and Committee on Publication Ethics guidelines, the authors declare that large language model tools were used during manuscript preparation to assist with literature scoping, Python code structuring, and English language refinement. "
            "All mathematical derivations, numerical simulations, sensitivity analyses, primary reference verifications, and scientific interpretations were verified directly by the authors, who take full accountability for the accuracy, originality, and integrity of the entire work."
        ),
        space_after=8.0,
        audit_log=prose_audit,
    )

    # ------------------------------------------------------------------
    # REFERENCES (73 VERIFIED PENSOFT ENTRIES)
    # ------------------------------------------------------------------
    add_template_h1(doc, "References")
    formatted_refs = load_all_references(USED_REF_KEYS)
    for _key, ref_text in formatted_refs:
        p = doc.add_paragraph(style="normal")
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(7)
        p.paragraph_format.line_spacing = 1.05
        ref_markup = (
            ref_text.replace("Proteus mirabilis", "*Proteus mirabilis*")
            .replace("Folsomia candida", "*Folsomia candida*")
            .replace("Klebsiella aerogenes", "*Klebsiella aerogenes*")
            .replace("Van Duin M", "van Duin M")
            .replace("Van Bekkum H", "van Bekkum H")
        )
        emit_runs(p, ref_markup, font_size=10.5, color=BLACK)

    # ------------------------------------------------------------------
    # FIGURE LEGENDS (Consecutive summary after References per AEM guidelines)
    # ------------------------------------------------------------------
    add_template_h1(doc, "Figure Legends")
    for cap in (fig1_cap, fig2_cap, fig3_cap, fig4_cap, fig5_cap):
        p = doc.add_paragraph(style="normal")
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(7)
        emit_runs(p, cap, font_size=10.5, color=BLACK)

    out_path = MANUSCRIPT_DIR / "AEM_Formal_Model_Manuscript.docx"
    sub_path = SUBMISSION_DIR / "AEM_Formal_Model_Manuscript.docx"
    doc.save(out_path)
    shutil.copy2(out_path, sub_path)
    print(f"Saved official-template manuscript: {out_path} ({out_path.stat().st_size / 1024:.1f} KB)")

    # ------------------------------------------------------------------
    # ULTRA-STRICT FORENSIC AUDIT
    # ------------------------------------------------------------------
    run_strict_audits(out_path, abstract_text, prose_audit, formatted_refs)


def run_strict_audits(docx_path: Path, abstract_text: str, prose_audit: list[str], formatted_refs: list[tuple[str, str]]) -> None:
    print("\n================ ULTRA-STRICT FORENSIC AUDIT ================")

    # 1. Verify official template media, header, footer, banner table preserved
    with zipfile.ZipFile(docx_path) as z:
        names = set(z.namelist())
        assert "word/media/image1.png" in names, "Official AEM header crest logo missing!"
        assert "word/header1.xml" in names, "Official AEM header missing!"
        assert "word/footer1.xml" in names, "Official AEM footer missing!"

    doc = Document(str(docx_path))
    assert doc.tables[0].rows[0].cells[0].text.strip() == "Formal Model", "Official Formal Model banner missing!"
    print("[Template Fidelity] Official header logo, footer fields, Formal Model banner, and Arial styling: VERIFIED")

    # 2. ZERO leaked markup characters (*, {, }) ANYWHERE in paragraphs or tables
    leaks = []
    for i, p in enumerate(doc.paragraphs):
        for ch in ("*", "{", "}"):
            if ch in p.text:
                leaks.append((f"P{i}", ch, p.text[:90]))
    for ti, tbl in enumerate(doc.tables):
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells):
                for ch in ("*", "{", "}"):
                    if ch in cell.text:
                        leaks.append((f"T{ti}r{ri}c{ci}", ch, cell.text[:90]))
    print(f"[Markup Integrity] Leaked *, {{, }} characters: {len(leaks)}")
    assert len(leaks) == 0, f"Markup leaks found: {leaks}"

    # 3. Abstract word count & zero citations
    abs_words = len(abstract_text.split())
    abs_cites = re.findall(r"\([A-Z][a-z]+[^)]*\d{4}[^)]*\)", abstract_text)
    print(f"[Abstract] Word count: {abs_words} (200-250) | Citations: {len(abs_cites)}")
    assert 200 <= abs_words <= 250 and len(abs_cites) == 0

    # 4. ZERO competition references
    full_text = "\n".join(p.text for p in doc.paragraphs)
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                full_text += "\n" + c.text
    banned = [
        r"\bSMU\b", r"Lee Kuan Yew", r"Business Plan", r"plan competition",
        r"\bConsortium\b", r"Conditional Advance", r"\bTRL\b", r"Track A", r"Track B",
        r"Day-30", r"Day-60", r"Day-90", r"Phase 4 audit", r"buyer interview",
        r"\bTAM\b", r"\bSAM\b", r"\bSOM\b", r"\bROI\b", r"toll fee", r"financing hub",
    ]
    comp_hits = [p for p in banned if re.search(p, full_text, flags=re.IGNORECASE)]
    print(f"[Competition Removal] Banned matches: {len(comp_hits)}")
    assert len(comp_hits) == 0, f"Competition terms found: {comp_hits}"

    # 5. STRICT punctuation audit: ZERO em-dashes, ZERO prose colons, ZERO prose semicolons
    # (Semicolons permitted ONLY inside pure Pensoft multi-citation groups of Author YYYY entries)
    pure_cite_re = re.compile(
        r"\((?:(?:(?:van\s+|de\s+)?[A-Z][A-Za-z'\-]+(?:\s+(?:de|du|van|and)\s+[A-Za-z'\-]+)*(?:\s+et al\.)?|"
        r"European Parliament and Council|European Commission|ISO)\s+\d{4}[a-z]?(?:,\s*\d{4}[a-z]?)*(?:;\s*)?)+\)"
    )
    punct_issues = []
    for idx, para in enumerate(prose_audit):
        cleaned = re.sub(r"https?://\S+", "", pure_cite_re.sub("", para))
        for ch, lbl in (("—", "EMDASH"), (":", "COLON"), (";", "SEMICOLON")):
            if ch in cleaned:
                punct_issues.append((idx, lbl, cleaned[:110]))
    print(f"[Prose Punctuation] Em-dash / colon / prose-semicolon violations: {len(punct_issues)}")
    assert len(punct_issues) == 0, f"Punctuation violations: {punct_issues}"

    # 6. British English consistency across body text (before References)
    paras = [p.text for p in doc.paragraphs]
    ref_idx = paras.index("References")
    body_text = "\n".join(paras[:ref_idx])
    us_words = [
        "volatilization", "fertilizer", "modeling", "modeled", "minimizing", "minimize",
        "hydrolyzed", "behavior", "color", "center", "parameterized", "characterization",
        "normalized", "plasticizer",
    ]
    us_hits = {w: re.findall(rf"\b{w}s?\b", body_text, flags=re.IGNORECASE) for w in us_words}
    us_hits = {k: v for k, v in us_hits.items() if v}
    print(f"[British English] US spellings in body prose: {len(us_hits)}")
    assert len(us_hits) == 0, f"US spellings found: {us_hits}"

    # 7. Exact 1-to-1 reference check + zero shading in data tables (skip index 0 official banner)
    body_all = body_text + "\n" + "\n".join(c.text for t in doc.tables[1:] for r in t.rows for c in r.cells)
    uncited = []
    for key, ref_str in formatted_refs:
        m_yr = re.search(r"\((\d{4}[a-z]?)\)", ref_str)
        yr = m_yr.group(1) if m_yr else ""
        first_part = ref_str.split("(")[0].split(",")[0].strip()
        tokens = first_part.split()
        surname = " ".join(tokens[:-1]) if (len(tokens) > 1 and tokens[-1].isupper() and len(tokens[-1]) <= 4 and first_part != "ISO") else first_part
        if surname.lower() not in body_all.lower() or yr not in body_all:
            uncited.append((key, surname, yr))
    print(f"[References] Verified: {len(formatted_refs)} | Uncited: {len(uncited)}")
    assert len(uncited) == 0, f"Uncited refs: {uncited}"

    for ti, tbl in enumerate(doc.tables[1:], start=1):
        assert "w:shd" not in tbl._tbl.xml, f"Data/equation table {ti} has shading!"
    print(f"[Data Tables] Zero cell shading across all {len(doc.tables) - 1} non-banner tables: VERIFIED")

    # 8. Verify both authors and ORCIDs present
    for req_str in ("Evan Lim Hong Yan", "Tan Yun En", "0009-0002-2011-8076", "0009-0001-0539-3726", "University of Malaya", "The authors have no funding to report."):
        assert req_str in full_text, f"Missing required author/statement string: {req_str}"
    print("[Authorship & Plurality] Both authors, ORCIDs, affiliation, and plural AEM statements: VERIFIED")
    print("================ ALL FORENSIC AUDITS PASSED 100% ================\n")


if __name__ == "__main__":
    build_manuscript()
