from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

OUTPUT = "TheraSense_Target_Country_Rubric_50pts_Revised_Grade_Bands.docx"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_cell_text(cell, text, bold=False, size=10):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(str(text))
    r.bold = bold
    r.font.name = "Times New Roman"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor(0, 0, 0)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_table(doc, headers, rows, widths=None, font_size=9):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, h in enumerate(headers):
        set_cell_text(hdr.cells[i], h, bold=True, size=font_size)
        set_cell_shading(hdr.cells[i], "D9E1F2")
        if widths:
            hdr.cells[i].width = Inches(widths[i])
    for row_data in rows:
        row = table.add_row()
        for i, value in enumerate(row_data):
            set_cell_text(row.cells[i], value, bold=False, size=font_size)
            if widths:
                row.cells[i].width = Inches(widths[i])
    doc.add_paragraph()
    return table


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    return p


def add_body(doc, text, bold_label=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.05
    if bold_label and text.startswith(bold_label):
        r1 = p.add_run(bold_label)
        r1.bold = True
        p.add_run(text[len(bold_label):])
    else:
        p.add_run(text)
    return p


def add_bullets(doc, items, level=0):
    for item in items:
        p = doc.add_paragraph(style="List Bullet" if level == 0 else "List Bullet 2")
        p.paragraph_format.space_after = Pt(2)
        p.add_run(item)


def add_criterion(doc, title, points, purpose, levels, keywords, examples):
    add_heading(doc, f"{title} — {points} points", 3)
    add_body(doc, f"Purpose: {purpose}", "Purpose:")
    rows = [(score, desc) for score, desc in levels]
    add_table(doc, ["Score", "Identifiable scoring standard"], rows, widths=[0.75, 6.55], font_size=9)
    add_body(doc, "Relevant keywords / semantically equivalent ideas:", "Relevant keywords / semantically equivalent ideas:")
    add_bullets(doc, keywords)
    add_body(doc, "Examples:", "Examples:")
    for score, example in examples:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f"{score}: ")
        r.bold = True
        p.add_run(f'“{example}”')


def add_calibration(doc, score, band, q1, q2, breakdown, why, improvement=None, raw_score=None):
    add_heading(doc, f"{score}/50 — {band}", 2)
    add_body(doc, "Question 1 answer:", "Question 1 answer:")
    p = doc.add_paragraph(q1)
    p.paragraph_format.left_indent = Inches(0.2)
    p.paragraph_format.space_after = Pt(7)
    add_body(doc, "Question 2 answer:", "Question 2 answer:")
    p = doc.add_paragraph(q2)
    p.paragraph_format.left_indent = Inches(0.2)
    p.paragraph_format.space_after = Pt(7)
    rows = [(name, value) for name, value in breakdown]
    add_table(doc, ["Criterion", "Score"], rows, widths=[5.8, 1.2], font_size=9)
    if raw_score is not None:
        add_body(doc, f"Detailed raw score: {raw_score}/50. Final score: {score}/50 after applying the good-faith minimum.")
    add_body(doc, f"Why this score: {why}", "Why this score:")
    if improvement:
        add_body(doc, f"What would move it to the next band: {improvement}", "What would move it to the next band:")
    doc.add_page_break()


doc = Document()
section = doc.sections[0]
section.top_margin = Inches(0.7)
section.bottom_margin = Inches(0.7)
section.left_margin = Inches(0.8)
section.right_margin = Inches(0.8)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Times New Roman"
normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
normal.font.size = Pt(11)
normal.font.color.rgb = RGBColor(0, 0, 0)
for style_name, size in [("Heading 1", 15), ("Heading 2", 13), ("Heading 3", 11.5)]:
    style = styles[style_name]
    style.font.name = "Times New Roman"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = RGBColor(0, 0, 0)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("TheraSense Target Country Defense Rubric")
r.bold = True
r.font.name = "Times New Roman"
r._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
r.font.size = Pt(18)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Detailed AI-Grading Version | Total: 50 points")
r.bold = True
r.font.size = Pt(12)

add_heading(doc, "Assignment Questions", 1)
add_body(doc, "Question 1: Which country do you recommend for TheraSense's international expansion? Explain your reasoning thoroughly using the information you gathered with the World Bank Tool.")
add_body(doc, "Question 2: How does your choice relate to the 4A Framework and TheraSense's overall strategy?")

add_heading(doc, "1. Grade Bands", 1)
add_body(doc, "Because the rubric uses 50 whole-number points, each raw point equals 2 percentage points. The lower boundary of each professor-defined percentage band is converted by rounding upward to the next attainable whole-number score. Raw scores themselves are not rounded or converted to a fixed grade.")

grade_rows = [
    ("48–50", "96–100%", "95–100%", "Exceptional", "Highly complete, accurate, and well-integrated analysis. Covers the country choice, World Bank evidence, TheraSense fit, 4A logic, company strategy, and execution conditions. A score of 50 also requires a non-obvious, well-supported insight that changes the recommendation, entry sequence, operating model, or conditions for expansion."),
    ("45–47", "90–94%", "90–94%", "Excellent", "Excellent command of the tool, case, and frameworks. Nearly all major reasoning points are present and well connected. Only a small number of advanced details, execution links, or extensions are missing."),
    ("43–44", "86–88%", "85–89%", "Good", "Good understanding with strong, case-specific reasoning. The main recommendation is well supported, but one or more areas—comparison logic, operational feasibility, differentiation, value capture, or synthesis—remain underdeveloped."),
    ("40–42", "80–84%", "80–84%", "Okay", "Correctly understands the main country-selection and Augment logic. Provides a defensible answer, but several parts remain general or incomplete."),
    ("38–39", "76–78%", "75–79%", "Developing", "Shows developing understanding. Uses some relevant data and framework language but misses several important links among evidence, market need, TheraSense capabilities, local execution, and strategy."),
    ("35–37", "70–74%", "70–74%", "Needs More", "Represents a serious, relevant attempt that answers both questions but provides limited evidence, comparison, framework application, or strategic synthesis."),
]
add_table(doc, ["Raw score", "Attainable %", "Professor's % band", "Grade band", "Description"], grade_rows, widths=[0.8, 0.8, 0.95, 0.95, 4.1], font_size=8)

add_body(doc, "Good-Faith Minimum Score Rule: A student who seriously answers both questions, makes an identifiable country recommendation, provides a usable 4A/strategy response, and gives at least basic relevant reasoning should normally receive no less than 35/50. Scores below 35 are reserved for materially incomplete, substantially off-topic, or almost entirely unsupported responses.", "Good-Faith Minimum Score Rule:")

add_heading(doc, "2. Rubric Recalibration After the New Grade Bands", 1)
add_body(doc, "The rubric remains a 50-point assessment because the assignment contains only two questions. The conclusion/reasoning balance remains 15 points for conclusions (30%) and 35 points for reasoning (70%).")
add_body(doc, "The previous version reserved 5/50 points, or 10% of the entire score, for exceptional insight. Under the new grade bands, that structure would cap a fully complete standard answer at 45/50 (90%), making the 95–100 Exceptional band unavailable without a large amount of extra-credit-style reasoning. The revised rubric therefore reduces Advanced Strategic Insight to 2 points and reallocates the other 3 points to standard case-based reasoning.")
add_body(doc, "Under the revised structure, a complete and exceptionally well-executed standard answer can earn 48/50 (96%, Exceptional). A score of 50/50 remains difficult and requires full base credit plus a genuinely non-obvious, actionable strategic insight.")

structure_rows = [
    ("Question 1", "Country Recommendation", "5"),
    ("Question 1", "Data-Grounded Justification", "10"),
    ("Question 1", "Fit with TheraSense's Needs", "10"),
    ("Question 2", "4A Identification", "5"),
    ("Question 2", "Augment Application", "7"),
    ("Question 2", "Link to TheraSense's Strategy", "6"),
    ("Question 2", "Overall Strategic Conclusion", "5"),
    ("Across both answers", "Advanced Strategic Insight", "2"),
    ("", "Total", "50"),
]
add_table(doc, ["Location", "Criterion", "Points"], structure_rows, widths=[1.55, 4.75, 0.7], font_size=9)

add_heading(doc, "3. General Grading Rules", 1)
add_bullets(doc, [
    "Grade semantic meaning, not exact wording. Keywords are cues, not required phrases.",
    "Use whole-number scores only. Do not assign half points or decimal scores.",
    "Do not require exact World Bank values, percentages, or rankings. Accurate directional or comparative statements are sufficient.",
    "Avoid cliff deductions. A weak or less-preferred country or 4A conclusion should affect the relevant conclusion points, but valid evidence and reasoning may still earn credit.",
    "Reasoning carries 70% of the score. Do not allow a preferred conclusion by itself to substitute for evidence and explanation.",
    "Do not reward length by itself. A concise response can receive full credit when it covers the required semantic checkpoints.",
    "Do not double-count the same statement. Credit one idea in more than one criterion only when it clearly performs separate analytical functions.",
    "Alternative country recommendations may earn full credit when the World Bank evidence is accurate, the trade-offs are explained, and the argument is internally consistent.",
    "A different 4A choice may earn substantial credit when it is explicitly defined and strongly defended; do not automatically award full credit merely because the student writes 'Augment.'",
    "Spelling and grammar are not separately graded unless the meaning cannot be understood.",
    "Apply the 35-point good-faith floor only after calculating the detailed raw score, and only when both questions are seriously answered.",
    "Do not award Advanced Strategic Insight points for risks or execution conditions already scored in the base rubric unless the student combines them into a genuinely new implication.",
])

doc.add_page_break()
add_heading(doc, "4. Detailed Scoring Criteria and Examples", 1)
add_heading(doc, "Question 1 Rubric — 25 points", 2)

add_criterion(
    doc,
    "1. Country Recommendation",
    5,
    "Evaluate whether the student makes one identifiable country choice. This criterion assesses the conclusion only; evidence is scored separately.",
    [
        ("5", "Clearly recommends one country, and the recommendation remains consistent with the later reasoning."),
        ("4", "Clearly recommends one country, but the later reasoning provides weak support or contains a minor inconsistency."),
        ("3", "Shows a clear preference but keeps two countries as nearly equal options or uses uncertain language that weakens the final choice."),
        ("2", "Discusses candidate countries but does not make a final choice."),
        ("1", "States only that TheraSense should expand internationally, without identifying a country."),
        ("0", "Blank, off-topic, or no identifiable recommendation."),
    ],
    ["exact country name", "first international market", "recommend", "best target", "preferred market", "selected country"],
    [
        ("5 points", "I recommend Japan as TheraSense's first international market."),
        ("3 points", "Japan and Singapore are both strong options, but I slightly prefer Japan."),
        ("2 points", "Japan has stronger healthcare demand, while Singapore has better digital infrastructure."),
        ("1 point", "TheraSense should expand outside the United States."),
    ],
)

add_heading(doc, "2. Data-Grounded Justification — 10 points", 2)
add_criterion(
    doc, "2A. Uses Relevant World Bank Indicators", 2,
    "Evaluate whether the student uses identifiable World Bank indicators that are relevant to country selection.",
    [("2", "Uses at least two relevant World Bank indicators or clearly identifiable tool measures."), ("1", "Uses only one relevant indicator, or refers only to the country's overall score without identifying an indicator."), ("0", "Uses no World Bank evidence or only unrelated information.")],
    ["population ages 65+", "aging population", "life expectancy", "health expenditure per capita", "GDP per capita", "internet users", "digital access", "health-system capacity", "other relevant World Bank indicators when relevance is explained"],
    [("2 points", "Japan has a large population aged 65 and older and high life expectancy."), ("1 point", "Japan received the highest overall score in my World Bank comparison."), ("0 points", "Japan is famous for advanced technology and good healthcare.")]
)
add_criterion(
    doc, "2B. Accurately Describes Country Performance", 2,
    "Evaluate whether the student accurately describes the country's direction, relative strength, or position on the indicators used.",
    [("2", "Accurately describes the country's performance or comparative position. Exact values and rankings are not required."), ("1", "The description is generally correct but vague, incomplete, or not clearly tied to the selected country's tool results."), ("0", "Does not describe performance or makes a materially inaccurate claim.")],
    ["high", "low", "large", "strong", "highest", "older", "above", "below", "performed well", "among the countries compared"],
    [("2 points", "Japan had the strongest aging profile among the countries I compared."), ("1 point", "Japan did well in the World Bank results."), ("0 points", "Japan had the highest GDP per capita in the comparison, when the tool results do not support that claim.")]
)
add_criterion(
    doc, "2C. Explains Why the Evidence Matters", 2,
    "Evaluate whether the student converts at least one indicator into a business or healthcare implication for TheraSense.",
    [("2", "Explains a clear mechanism linking an indicator to healthcare demand, RPM demand, purchasing capacity, or market readiness."), ("1", "States that the indicator is attractive but gives only a broad or incomplete explanation."), ("0", "Lists an indicator without explaining why it matters.")],
    ["chronic disease", "long-term care", "continuous monitoring", "RPM", "early intervention", "ability to pay", "digital infrastructure", "hospital adoption", "market readiness"],
    [("2 points", "A larger elderly population increases the need for long-term monitoring of heart failure, diabetes, COPD, and hypertension."), ("1 point", "An aging population is good for TheraSense."), ("0 points", "Japan has a large elderly population.")]
)
add_criterion(
    doc, "2D. Uses Evidence to Support the Recommendation", 2,
    "Evaluate whether the student uses the evidence to justify selecting the country rather than merely listing facts.",
    [("2", "Clearly explains why the cited evidence supports selecting the country for TheraSense."), ("1", "The evidence is relevant, but the connection to the final country choice is implied or weak."), ("0", "The evidence is disconnected from the recommendation or supports a different conclusion without explanation.")],
    ["therefore", "supports", "best fit", "strongest opportunity", "reason to enter", "justifies the choice", "closely matches"],
    [("2 points", "Because aging-related healthcare demand closely matches TheraSense's RPM model, Japan is the strongest target."), ("1 point", "Japan has an aging population, so it may be a good option."), ("0 points", "Japan has high life expectancy. I recommend Germany.")]
)
add_criterion(
    doc, "2E. Shows Comparative Decision Logic", 2,
    "Evaluate whether the recommendation results from comparing the selected country with alternatives and explaining why it wins.",
    [("2", "Compares the selected country with at least one alternative or trade-off and explains the main reason the selected country is stronger."), ("1", "Says the country ranked or performed better overall but does not explain the comparison logic."), ("0", "Provides no indication that alternatives were considered.")],
    ["compared with", "versus", "among the countries", "stronger than", "better fit than", "although", "while", "trade-off", "other options"],
    [("2 points", "Singapore has stronger digital infrastructure, but Japan's aging-related demand is more directly connected to TheraSense's offering."), ("1 point", "Japan scored highest overall."), ("0 points", "Japan is an attractive market.")]
)

add_heading(doc, "3. Fit with TheraSense's Needs — 10 points", 2)
add_criterion(
    doc, "3A. Identifies a Relevant Healthcare Need", 2,
    "Evaluate whether the student identifies a specific healthcare need in the selected country that is relevant to TheraSense.",
    [("2", "Identifies a specific and relevant healthcare need."), ("1", "Mentions a relevant need but describes it only broadly."), ("0", "Provides only a general market-size statement or no healthcare need.")],
    ["aging population", "elderly care", "chronic disease", "heart failure", "diabetes", "COPD", "hypertension", "hospital readmissions", "post-discharge care", "long-term care"],
    [("2 points", "Japan's older population creates a large need for long-term management of chronic conditions."), ("1 point", "Japan has growing healthcare needs."), ("0 points", "Japan is a large and wealthy market.")]
)
add_criterion(
    doc, "3B. Connects the Need to RPM or Early Intervention", 2,
    "Evaluate whether the student explains why the identified need creates demand for TheraSense's service category.",
    [("2", "Explains why the need creates demand for remote monitoring, continuous monitoring, early detection, early intervention, or reduced readmissions."), ("1", "Mentions RPM or monitoring but does not explain the mechanism."), ("0", "Does not connect the healthcare need to TheraSense's service category.")],
    ["remote patient monitoring", "continuous monitoring", "early detection", "detect deterioration", "early intervention", "reduce admissions", "reduce readmissions", "monitor outside the hospital"],
    [("2 points", "Older patients with chronic conditions benefit from continuous monitoring that can identify deterioration before hospitalization."), ("1 point", "Japan would have demand for RPM."), ("0 points", "Japan needs more healthcare technology.")]
)
add_criterion(
    doc, "3C. Connects the Country to a Specific TheraSense Capability", 2,
    "Evaluate whether the student links the country's need to a specific TheraSense capability and explains how it helps.",
    [("2", "Connects the need to at least one specific capability and explains its value."), ("1", "Names a capability or says TheraSense has strong technology but does not explain the fit."), ("0", "Does not connect market need to a TheraSense capability.")],
    ["predictive algorithms", "24–72 hours", "clinical validation", "87% sensitivity", "EHR integration", "nurse-supported care", "24/7 nurses", "biosensors", "cloud platform", "high-tech/high-touch"],
    [("2 points", "TheraSense's predictive algorithms could help Japanese hospitals detect deterioration earlier and prevent avoidable admissions."), ("1 point", "TheraSense has strong predictive technology."), ("0 points", "TheraSense is an innovative company.")]
)
add_criterion(
    doc, "3D. Identifies a Country-Specific Entry Condition or Limitation", 2,
    "Evaluate whether the student identifies a practical condition that affects adoption, delivery, or payment in the selected country.",
    [("2", "Identifies at least one country-specific condition or risk and explains its effect."), ("1", "Names a relevant condition or risk but does not explain its impact."), ("0", "Provides no practical condition or only says international expansion is difficult.")],
    ["reimbursement", "payment", "regulation", "approval", "data privacy", "EHR compatibility", "provider capacity", "clinical staffing", "language", "hospital procurement", "local implementation", "payer access"],
    [("2 points", "Japan is attractive, but local reimbursement rules will determine whether hospitals and payers can fund RPM at scale."), ("1 point", "Japan has reimbursement and regulatory risks."), ("0 points", "There may be challenges when entering Japan.")]
)
add_criterion(
    doc, "3E. Assesses Organizational Feasibility and Scaling Fit", 2,
    "Evaluate whether the student considers whether TheraSense can actually serve the selected country given its existing operating and scaling constraints.",
    [("2", "Identifies at least one relevant TheraSense constraint and explains how it affects the feasibility or pace of entry."), ("1", "Names a relevant company constraint but does not connect it clearly to the selected country or entry feasibility."), ("0", "Does not assess organizational feasibility or assumes demand can be served automatically.")],
    ["clinical labor", "nursing capacity", "high-touch delivery", "implementation capacity", "integration engineers", "sales capacity", "device supply", "regulatory validation", "customer support", "scaling bottleneck", "pace of rollout"],
    [("2 points", "Japan may offer strong demand, but TheraSense's nurse-supported model will be feasible only if it can add local clinical capacity without worsening its existing labor bottleneck."), ("1 point", "TheraSense may face nursing and implementation constraints."), ("0 points", "High demand means TheraSense can scale quickly.")]
)

doc.add_page_break()
add_heading(doc, "Question 2 Rubric — 23 points", 2)

add_criterion(
    doc, "4. 4A Identification", 5,
    "Evaluate whether the student identifies the relevant 4A logic. Augment is the strongest expected answer, but another 4A may earn substantial credit when it is clearly defined and consistently defended.",
    [("5", "Clearly identifies Augment and remains consistent with that choice throughout the explanation."), ("4", "Identifies Augment but provides limited explanation, or selects another 4A with a strong and internally consistent defense."), ("3", "Mentions Augment but does not clearly understand its meaning, or selects another 4A with only partial support."), ("2", "Discusses localization or international strategy but does not correctly identify the 4A category."), ("1", "Mentions the 4A framework without making a usable selection."), ("0", "Blank, off-topic, or no connection to the 4A framework.")],
    ["Augment", "augmentation", "add capabilities", "strengthen capabilities", "extend the existing model", "local adaptation"],
    [("5 points", "This choice follows Augment because TheraSense would combine its existing strengths with new local capabilities."), ("3 points", "This is Augment because the company is expanding internationally."), ("2 points", "TheraSense will need to localize the service for Japan."), ("1 point", "This relates to the 4A Framework.")]
)

add_heading(doc, "5. Augment Application — 7 points", 2)
add_criterion(
    doc, "5A. Explains the Transfer of Existing Strengths", 2,
    "Evaluate whether the student identifies a specific existing TheraSense strength and explains that it can be used in the target country.",
    [("2", "Identifies at least one specific existing strength and explains how it transfers or creates value in the country."), ("1", "Mentions a company strength but does not explain how it transfers."), ("0", "Does not discuss transferable TheraSense capabilities.")],
    ["predictive algorithms", "clinical evidence", "clinical validation", "platform", "biosensors", "EHR integration experience", "nurse-supported model", "early-warning capability", "implementation experience"],
    [("2 points", "TheraSense can bring its clinically validated predictive algorithms and RPM platform into Japan."), ("1 point", "TheraSense has strong algorithms."), ("0 points", "TheraSense should create a completely new product for Japan.")]
)
add_criterion(
    doc, "5B. Explains the Need to Add Local Capabilities", 2,
    "Evaluate whether the student explains that TheraSense must add target-country capabilities rather than simply copying the U.S. model.",
    [("2", "Explains the need to add country-specific capabilities and makes clear that the U.S. model cannot be transferred unchanged."), ("1", "Says the offering needs adaptation or localization but does not explain what kind of capability is missing."), ("0", "Assumes the U.S. model can be transferred unchanged or does not discuss local capabilities.")],
    ["add local capabilities", "localize", "adapt", "cannot copy the U.S. model", "country-specific knowledge", "local market access", "local operations"],
    [("2 points", "TheraSense cannot simply copy its U.S. model; it must add capabilities that fit Japan's healthcare system."), ("1 point", "The product should be localized."), ("0 points", "TheraSense can use the same model everywhere because the technology is proven.")]
)
add_criterion(
    doc, "5C. Gives a Meaningful Local-Capability Example", 2,
    "Evaluate whether the student names a specific capability TheraSense must add and explains why it matters in the selected country.",
    [("2", "Names at least one specific local capability and explains its role."), ("1", "Names a relevant local capability but does not explain why it matters."), ("0", "Provides no specific local-capability example.")],
    ["regulatory knowledge", "approval pathway", "reimbursement access", "payer relationships", "hospital relationships", "local EHR knowledge", "data-privacy compliance", "local clinical operations", "local nursing", "language localization", "procurement knowledge"],
    [("2 points", "TheraSense needs local reimbursement expertise because patient demand will not become revenue unless hospitals or payers fund the service."), ("1 point", "TheraSense needs reimbursement knowledge and hospital relationships."), ("0 points", "TheraSense needs local support.")]
)
add_criterion(
    doc, "5D. Distinguishes Augment from Simple Transfer or Generic Adaptation", 1,
    "Evaluate whether the student shows that Augment preserves valuable core capabilities while adding missing local capabilities, rather than copying the U.S. model unchanged or redesigning everything from scratch.",
    [("1", "Clearly distinguishes the Augment logic, explicitly or implicitly, from simple standardization, generic localization, or complete reinvention."), ("0", "Uses the word Augment without showing what remains core and what must be added.")],
    ["retain the core platform", "preserve differentiation", "add rather than replace", "not simple standardization", "not complete reinvention", "global core plus local capabilities"],
    [("1 point", "This is Augment rather than simple adaptation because TheraSense keeps its predictive platform and clinical model while adding local reimbursement and delivery capabilities."), ("0 points", "This is Augment because the service will be localized.")]
)

add_heading(doc, "6. Link to TheraSense's Strategy — 6 points", 2)
add_criterion(
    doc, "6A. Connects to the Need for a New Growth Path", 2,
    "Evaluate whether the country choice addresses TheraSense's company-level need for growth beyond the United States.",
    [("2", "Connects the recommendation to slowing U.S. growth, domestic maturity, or the need for international growth."), ("1", "States that international expansion can create growth but does not connect it to TheraSense's current situation."), ("0", "Provides no company-growth connection.")],
    ["slowing U.S. growth", "domestic market maturity", "new growth path", "international growth", "growth beyond the U.S.", "next market"],
    [("2 points", "Japan provides a new growth path as TheraSense's U.S. revenue growth slows."), ("1 point", "Japan could help TheraSense grow."), ("0 points", "Japan has a large economy.")]
)
add_criterion(
    doc, "6B. Connects to Competitive Differentiation", 2,
    "Evaluate whether the country choice allows TheraSense to use, preserve, or strengthen a specific competitive advantage.",
    [("2", "Explains how the country enables TheraSense to preserve or strengthen a specific advantage."), ("1", "Mentions a company strength but does not explain its strategic importance or differentiation."), ("0", "Does not connect the choice to competitive advantage.")],
    ["preserve differentiation", "predictive accuracy", "clinical validation", "EHR integration", "high-tech/high-touch", "nurse-supported care", "premium clinical model", "difficult to copy", "early-warning advantage"],
    [("2 points", "Japan allows TheraSense to compete on clinically validated early-warning algorithms rather than basic device monitoring alone."), ("1 point", "TheraSense can use its predictive algorithms in Japan."), ("0 points", "TheraSense should enter because it is a strong company.")]
)
add_criterion(
    doc, "6C. Provides a Credible Delivery and Value-Capture Path", 2,
    "Evaluate whether the student explains how TheraSense could deliver the service and convert market demand into revenue.",
    [("2", "Explains at least one credible delivery and/or payment path and how it would work."), ("1", "Mentions hospitals, payers, partners, or sales generally but does not explain the delivery or payment path."), ("0", "Provides no delivery or value-capture logic.")],
    ["hospital partnership", "payer partnership", "reimbursement", "hospital purchasing", "PMPM contract", "enterprise contract", "local implementation", "clinical partner", "local nursing operations", "EHR integration", "subscription"],
    [("2 points", "TheraSense could partner with local hospitals and payers to integrate monitoring into clinical workflows and receive reimbursement for ongoing RPM."), ("1 point", "TheraSense could sell the service to hospitals."), ("0 points", "TheraSense can make money because many patients need care.")]
)

add_criterion(
    doc, "7. Overall Strategic Conclusion", 5,
    "Evaluate whether the student synthesizes the country recommendation, 4A logic, company strategy, and an important execution condition. Detailed evidence is scored above.",
    [("5", "Clearly summarizes why the country fits Augment and TheraSense's strategy while recognizing an important execution requirement or condition."), ("4", "Clearly connects the country, Augment, and overall strategy but does not recognize an execution condition."), ("3", "Provides a generally correct strategic conclusion but connects only two of the three elements: country, 4A, and company strategy."), ("2", "Mostly repeats the country choice or the word Augment without meaningful synthesis."), ("1", "Provides a very vague closing statement."), ("0", "No strategic conclusion.")],
    ["overall", "therefore", "fits Augment", "new growth path", "preserve strengths", "add local capabilities", "local adaptation", "execution requirement", "monetize", "deliver locally"],
    [("5 points", "Overall, Japan fits Augment because it offers a new growth market where TheraSense can use its core technology, but success depends on adding local reimbursement and clinical-delivery capabilities."), ("4 points", "Overall, Japan fits Augment and gives TheraSense a strong international growth opportunity."), ("3 points", "Japan supports TheraSense's growth strategy and is a good international market."), ("2 points", "Therefore, I recommend Japan and Augment."), ("1 point", "Overall, this is a good strategy.")]
)

add_criterion(
    doc, "8. Advanced Strategic Insight", 2,
    "Reserve the final two points for reasoning that goes beyond the standard World Bank, case, and 4A analysis. Do not award these points for longer answers, extra indicators, polished wording, or risks already scored elsewhere.",
    [("2", "Develops a non-obvious, well-supported insight that connects multiple facts and produces an actionable change to the country recommendation, entry sequence, operating model, or conditions for expansion."), ("1", "Adds a relevant non-obvious trade-off or extension beyond the base criteria, but the mechanism or strategic implication is incomplete."), ("0", "Provides no extension beyond the standard rubric, repeats a standard risk, or gives an unsupported opinion.")],
    ["no fixed keywords", "second-order effect", "limitation of the World Bank ranking", "staged pilot", "validation milestone", "nurse workload", "algorithm validation", "reimbursement trigger", "first market versus best long-term market"],
    [("2 points", "Japan's aging profile increases demand but may also intensify TheraSense's nursing bottleneck. TheraSense should therefore begin with a hospital pilot and make expansion conditional on reimbursement, algorithm performance, and nurse workload."), ("1 point", "Japan may have strong demand but could be difficult to serve because the care model requires nurses."), ("0 points", "Japan has regulatory risk, so TheraSense should be careful.")]
)

add_heading(doc, "5. Targeted AI Feedback Rules", 1)
feedback_rows = [
    ("Country choice based only on an overall score", "Your recommendation cites the overall World Bank score but does not identify which indicators drive the decision. Name the relevant measures and explain how they connect to TheraSense's market opportunity."),
    ("Indicators listed without a mechanism", "Your answer identifies country data but does not explain why those indicators create demand, readiness, or purchasing capacity for TheraSense."),
    ("Augment named without application", "Your answer labels the strategy as Augment but does not show what TheraSense would transfer, what local capabilities it must add, and why the U.S. model cannot simply be copied."),
    ("Demand discussed without value capture", "Your answer explains healthcare need but not how TheraSense would deliver the service or get paid. Consider hospital and payer partnerships, reimbursement, local clinical operations, and EHR integration."),
    ("Strong demand but no feasibility analysis", "Your answer assumes that market demand can be served automatically. Consider TheraSense's clinical labor, implementation, integration, device-supply, and regulatory-validation constraints."),
    ("Alternative country or 4A choice", "Do not penalize the choice itself. Score the accuracy of the evidence, internal consistency, framework definition, and quality of the trade-off analysis."),
]
add_table(doc, ["When this issue appears", "Specific feedback"], feedback_rows, widths=[2.15, 5.15], font_size=8.5)

doc.add_page_break()
add_heading(doc, "6. Full-Answer Calibration Examples by Grade Band", 1)
add_body(doc, "These examples are calibration anchors, not fixed model answers. Equivalent reasoning should receive equivalent credit. Scores reflect the revised 50-point structure and the professor's percentage grade bands.")

add_calibration(
    doc, 35, "Needs More",
    "I recommend Japan. The World Bank tool shows that Japan has a large older population and high life expectancy. This means the country will need more chronic-disease care and monitoring. TheraSense's predictive system could help hospitals find problems earlier, although local regulation may be challenging.",
    "This is Augment because TheraSense can use its technology and add local regulatory knowledge. Japan could help the company grow internationally, and it could work with hospitals. Overall, Japan and Augment are a reasonable strategy.",
    [("Country Recommendation", "5/5"), ("Data-Grounded Justification", "7/10"), ("Fit with TheraSense's Needs", "7/10"), ("4A Identification", "5/5"), ("Augment Application", "4/7"), ("Link to Strategy", "3/6"), ("Overall Strategic Conclusion", "2/5"), ("Advanced Strategic Insight", "0/2"), ("Raw Total", "33/50"), ("Final Total", "35/50")],
    "The student seriously answers both questions and provides recognizable evidence and framework reasoning, but the comparison is absent, local conditions are only named, organizational feasibility is missing, and the strategy link and conclusion are weak. The detailed raw score is 33, so the 35-point good-faith minimum applies.",
    "Explain why Japan beats another candidate, specify what local capabilities must be added and why, connect growth to TheraSense's current situation, and provide a credible delivery/payment path.",
    raw_score=33,
)

add_calibration(
    doc, 38, "Developing",
    "I recommend Japan. It performed strongly on population ages 65+ and life expectancy, which suggests sustained need for chronic-disease management and remote monitoring. Japan appears stronger than the other countries on aging-related demand, although some alternatives may have better digital infrastructure. TheraSense's predictive algorithms could support early intervention. Reimbursement and approval could affect adoption.",
    "This choice follows Augment. TheraSense can transfer its predictive algorithms and clinical experience while adding Japanese regulatory and reimbursement knowledge. Japan provides a new growth market as U.S. growth slows. A local hospital partner could help deliver the service. Overall, Japan fits Augment and TheraSense's growth strategy.",
    [("Country Recommendation", "5/5"), ("Data-Grounded Justification", "8/10"), ("Fit with TheraSense's Needs", "8/10"), ("4A Identification", "5/5"), ("Augment Application", "5/7"), ("Link to Strategy", "4/6"), ("Overall Strategic Conclusion", "3/5"), ("Advanced Strategic Insight", "0/2"), ("Total", "38/50")],
    "The response understands the central logic and uses relevant data, but the comparative decision is thin, it does not assess TheraSense's operating constraints, the local-capability explanation is incomplete, and the delivery and differentiation logic remain general.",
    "Add stronger comparison, explain local capability roles, assess clinical and implementation feasibility, and synthesize country, Augment, strategy, and execution conditions.",
)

add_calibration(
    doc, 41, "Okay",
    "I recommend Japan. In the World Bank comparison, Japan performed strongly on population ages 65+ and life expectancy. These indicators imply durable demand for chronic-disease management, continuous monitoring, and early intervention. Japan had the clearest need fit among the countries reviewed, although Singapore offered stronger digital readiness. TheraSense's predictive algorithms and nurse-supported monitoring match this need. Entry would still depend on reimbursement and regulatory approval.",
    "The recommendation follows Augment. TheraSense can transfer its predictive platform, clinical evidence, and EHR integration experience while adding Japanese regulatory, reimbursement, hospital, and clinical-delivery capabilities. Japan creates an international growth opportunity as U.S. growth slows. TheraSense could work with local hospitals to deliver the service. Overall, Japan fits Augment and the company's growth strategy, although local adaptation is required.",
    [("Country Recommendation", "5/5"), ("Data-Grounded Justification", "9/10"), ("Fit with TheraSense's Needs", "8/10"), ("4A Identification", "5/5"), ("Augment Application", "6/7"), ("Link to Strategy", "4/6"), ("Overall Strategic Conclusion", "4/5"), ("Advanced Strategic Insight", "0/2"), ("Total", "41/50")],
    "The answer is correct and coherent, with clear data-to-demand and Augment reasoning. It does not assess TheraSense's ability to scale the high-touch model, does not fully explain competitive differentiation or value capture, and does not clearly distinguish Augment from generic localization.",
    "Add organizational feasibility, explain how TheraSense preserves differentiation, clarify how hospitals or payers fund delivery, and distinguish the Augment mechanism more precisely.",
)

add_calibration(
    doc, 43, "Good",
    "I recommend Japan. Japan performed strongly on population ages 65+ and life expectancy in the World Bank comparison, indicating a large and persistent need for chronic-disease management. These conditions support remote monitoring and early intervention. Compared with Singapore, Japan offers a stronger healthcare-need fit even though Singapore may have better digital infrastructure. TheraSense's predictive algorithms, EHR integration, and nurse-supported model could help reduce deterioration and readmissions. Reimbursement and regulatory approval will shape adoption, and the labor-intensive delivery model may require additional local clinical capacity.",
    "This choice follows Augment. TheraSense can transfer its predictive platform, clinical evidence, EHR experience, and care protocols while adding Japanese reimbursement expertise, hospital relationships, regulatory knowledge, and clinical operations. Japan provides a new growth path as U.S. growth slows and allows TheraSense to preserve its early-warning differentiation. Local hospitals could support delivery, although the payment path would still need to be confirmed. Overall, Japan fits Augment and TheraSense's strategy, with local adaptation required for successful entry.",
    [("Country Recommendation", "5/5"), ("Data-Grounded Justification", "9/10"), ("Fit with TheraSense's Needs", "9/10"), ("4A Identification", "5/5"), ("Augment Application", "6/7"), ("Link to Strategy", "5/6"), ("Overall Strategic Conclusion", "4/5"), ("Advanced Strategic Insight", "0/2"), ("Total", "43/50")],
    "The response is strong and case specific. It recognizes operational feasibility and differentiation, but some comparison evidence is still broad, the Augment distinction is implicit, the payment mechanism is not fully developed, and the conclusion does not state a precise execution condition.",
    "Clarify the comparison, distinguish Augment from simple adaptation, specify the value-capture path, and state the most important condition for entry success.",
)

add_calibration(
    doc, 46, "Excellent",
    "I recommend Japan. In the World Bank comparison, Japan performed strongly on population ages 65+ and life expectancy, indicating sustained demand for chronic-disease management, post-discharge monitoring, and early intervention. High digital access also supports patient data transmission. Singapore may offer easier digital implementation, but Japan's aging-related need is more directly aligned with TheraSense's RPM model. TheraSense's clinically validated predictive algorithms, biosensors, EHR integration, and nurse-supported care could help Japanese providers identify deterioration and reduce avoidable utilization. Reimbursement, regulatory approval, data rules, and local clinical staffing would determine whether the opportunity can be implemented at scale.",
    "The choice follows Augment. TheraSense should retain and transfer its predictive platform, clinical evidence, algorithms, EHR knowledge, and quality standards while adding Japanese regulatory, reimbursement, hospital, procurement, and clinical-delivery capabilities. This is Augment rather than simple adaptation because the core differentiated model remains intact while missing local capabilities are added. Japan creates a new growth path as U.S. growth slows and allows TheraSense to compete on clinically validated early warning. Local hospitals and payers could provide the delivery and reimbursement path. Overall, Japan fits Augment and TheraSense's strategy, but successful entry requires local reimbursement and delivery capabilities.",
    [("Country Recommendation", "5/5"), ("Data-Grounded Justification", "10/10"), ("Fit with TheraSense's Needs", "9/10"), ("4A Identification", "5/5"), ("Augment Application", "7/7"), ("Link to Strategy", "6/6"), ("Overall Strategic Conclusion", "4/5"), ("Advanced Strategic Insight", "0/2"), ("Total", "46/50")],
    "The answer is highly complete and precise. It fully applies the World Bank evidence, Augment logic, differentiation, and value-capture path. The remaining gap is that organizational feasibility is recognized but not fully connected to a specific scaling implication, and the final conclusion does not identify a sufficiently concrete execution condition or decision rule.",
    "Explain how TheraSense should manage its nursing and implementation constraints and make the final recommendation conditional on a specific operational or market requirement.",
)

add_calibration(
    doc, 48, "Exceptional — Complete Standard Answer",
    "I recommend Japan as TheraSense's first international market. In the World Bank comparison, Japan performed strongly on population ages 65+ and life expectancy, indicating sustained need for long-term chronic-disease management. Its digital access also supports remote data transmission. Compared with Singapore, Japan offers a stronger direct match between healthcare need and TheraSense's RPM model, even though Singapore may provide easier digital implementation. TheraSense's predictive algorithms, clinical evidence, EHR integration, biosensors, and nurse-supported service could help Japanese providers detect deterioration earlier and reduce avoidable admissions. However, adoption and value capture depend on regulatory approval, reimbursement, local EHR integration, and sufficient clinical staffing. Because TheraSense already faces nursing and implementation constraints, the market is attractive only if it can add local delivery capacity without weakening service quality.",
    "The choice follows Augment. TheraSense should retain and transfer its core platform, predictive algorithms, clinical evidence, care protocols, data standards, and quality model while adding Japanese regulatory, reimbursement, hospital, procurement, language, data-privacy, and clinical-delivery capabilities. This is Augment rather than simple standardization or generic adaptation: the company preserves the differentiated global core and adds the local capabilities required to commercialize it. Japan provides a new growth path as U.S. growth slows and allows TheraSense to preserve its clinically validated early-warning and high-tech/high-touch differentiation. Local hospital and payer partnerships could provide the implementation, clinical-delivery, and payment path. Overall, Japan fits Augment and TheraSense's strategy, but entry should proceed only after the company confirms reimbursement and secures sufficient local clinical and implementation capacity.",
    [("Country Recommendation", "5/5"), ("Data-Grounded Justification", "10/10"), ("Fit with TheraSense's Needs", "10/10"), ("4A Identification", "5/5"), ("Augment Application", "7/7"), ("Link to Strategy", "6/6"), ("Overall Strategic Conclusion", "5/5"), ("Advanced Strategic Insight", "0/2"), ("Total", "48/50")],
    "The response earns full base credit. It is accurate, comparative, case specific, operationally grounded, and fully integrates country selection, Augment, company strategy, and execution conditions. It does not earn the final two points because it does not develop an additional non-obvious implication beyond the standard rubric requirements.",
    "To reach 50, connect multiple facts into a new second-order implication that changes the entry sequence, operating model, or conditions for expansion.",
)

add_calibration(
    doc, 50, "Exceptional — Highest Anchor",
    "I recommend Japan as TheraSense's first international market. In the World Bank comparison, Japan performed strongly on population ages 65+ and life expectancy, indicating sustained demand for chronic-disease management, post-discharge monitoring, and early intervention. Its digital access supports remote data transmission. Singapore may offer easier digital implementation, but Japan presents the strongest direct alignment between healthcare need and TheraSense's RPM model. TheraSense's predictive algorithms, clinical evidence, EHR integration, biosensors, and nurse-supported service could help providers identify deterioration and reduce avoidable utilization. Reimbursement, regulatory approval, data rules, EHR compatibility, and local clinical capacity remain necessary conditions. TheraSense's own nursing and implementation constraints mean that high demand is valuable only if the delivery model can scale without reducing clinical quality.",
    "The choice follows Augment. TheraSense should transfer its platform, predictive algorithms, clinical evidence, protocols, data standards, and quality model while adding Japanese regulatory, reimbursement, hospital, procurement, language, privacy, and clinical-delivery capabilities. This is Augment because the differentiated global core remains intact while the company adds locally embedded capabilities it does not currently possess. Japan creates a new growth path as U.S. growth slows and supports TheraSense's clinically validated early-warning differentiation. Local hospitals and payers can provide implementation, clinical delivery, and reimbursement. However, the World Bank ranking measures broad demand and readiness; it does not show whether Japan can support TheraSense's labor-intensive nurse model or whether U.S.-validated algorithms will perform equally well in local populations. I would therefore begin with a limited hospital-partner pilot that tests reimbursement, local algorithm performance, alert volume, nurse time per patient, implementation cost, and readmission outcomes. Japan should remain the first-choice market only if the pilot confirms that value capture and clinical delivery can scale.",
    [("Country Recommendation", "5/5"), ("Data-Grounded Justification", "10/10"), ("Fit with TheraSense's Needs", "10/10"), ("4A Identification", "5/5"), ("Augment Application", "7/7"), ("Link to Strategy", "6/6"), ("Overall Strategic Conclusion", "5/5"), ("Advanced Strategic Insight", "2/2"), ("Total", "50/50")],
    "The answer earns all base points and adds a non-obvious, actionable insight. It connects limitations of the World Bank ranking, local algorithm validity, market demand, nursing capacity, and a staged pilot with measurable decision conditions. The insight materially changes the entry sequence and the conditions under which Japan remains the preferred country.",
)

add_heading(doc, "7. AI Grader Output Checklist", 1)
add_bullets(doc, [
    "Assign an integer score to every criterion and subcriterion.",
    "Quote or paraphrase the specific student statement that earned each point whenever practical.",
    "Identify the exact missing semantic checkpoint when points are deducted.",
    "Do not use comments such as 'needs more depth' without naming the missing idea.",
    "Do not deduct solely because the answer is short.",
    "Do not require listed keywords verbatim.",
    "Do not award Advanced Strategic Insight points for standard risks already scored elsewhere.",
    "Confirm that all sub-scores add to a maximum of 50.",
    "Calculate the percentage as raw score divided by 50, then use the raw-score grade-band mapping in Section 1.",
    "Apply the 35-point floor only to a serious answer that addresses both assignment questions.",
])

# Footer with page numbers
for section in doc.sections:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("TheraSense Target Country Defense Rubric")
    run.font.name = "Times New Roman"
    run.font.size = Pt(9)

# Normalize font in every run, including table text.
for paragraph in doc.paragraphs:
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.color.rgb = RGBColor(0, 0, 0)
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                    run.font.color.rgb = RGBColor(0, 0, 0)

doc.save(OUTPUT)
print(OUTPUT)
