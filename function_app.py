import azure.functions as func
import logging
import json
import base64
import io
from docx import Document as DocxReader
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Mm, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import OxmlElement
import re
import os
import requests
import shutil
import tempfile
from docx.oxml.ns import qn
import copy
from PIL import Image, ImageEnhance


app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)

def extract_text_from_docx(docx_bytes: bytes) -> str:
    doc = DocxReader(io.BytesIO(docx_bytes))
    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.text.strip():
                        paragraphs.append(p.text.strip())
    return "\n".join(paragraphs)

def build_staffing_json(roles_output: list) -> dict:
    return {"roles": roles_output}

# --------------------------------------------------------------------
# Tailored resume
# --------------------------------------------------------------------

# HTTP TRIGGER
@app.route(route="tailor_resume_to_rfq", methods=["POST"])
def tailor_resume_to_rfq(req: func.HttpRequest) -> func.HttpResponse:
    logging.info("tailor_resume_to_rfq triggered.")

    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse("Invalid JSON body.", status_code=400)

    proposal_b64      = body.get("proposal_content")
    proposal_filename = body.get("proposal_filename", "proposal.docx")
    resumes           = body.get("resumes", [])
    resume_filename   = resumes[0].get("filename", "resume.docx") if resumes else "resume.docx"

    if not proposal_b64:
        return func.HttpResponse("Missing 'proposal_content'.", status_code=400)
    if not resumes:
        return func.HttpResponse("Missing 'resumes'.", status_code=400)

    # 1. Decode proposal
    try:
        proposal_bytes = base64.b64decode(proposal_b64)
        proposal_text  = extract_text_from_docx(proposal_bytes)
    except Exception as e:
        return func.HttpResponse(f"Failed to read proposal: {e}", status_code=500)
    

    # 2. Extract resume texts
    resume_texts = []
    for r in resumes:
        try:
            r_bytes = base64.b64decode(r["content"])
            r_text  = extract_text_from_docx(r_bytes)
            resume_texts.append({"filename": r["filename"], "text": r_text})
        except Exception as e:
            logging.warning(f"Could not read resume {r.get('filename')}: {e}")

    # 3. Call GPT for engagement summary + ranked candidate names
    try:
        result = engagement_summary_gpt(proposal_text, resume_texts)
    except Exception as e:
        logging.error(f"GPT error: {e}")
        return func.HttpResponse(f"GPT call failed: {e}", status_code=500)
    
    engagement = result.get("engagement", {})
    role       = result.get("role", {})      

    solution_overviews = {}
    for candidate in role.get("candidates", []):
        name = candidate.get("name", "unknown")
        try:
            solution_overviews[name] = solution_overview_gpt(engagement, candidate, proposal_text)
        except Exception as e:
            logging.warning(f"Solution overview GPT failed for {name}: {e}")
            solution_overviews[name] = ""

    logo_bytes = None
    try:
        logo_path = os.path.join(os.path.dirname(__file__), "logo3.png")
        with open(logo_path, "rb") as f:
            logo_bytes = f.read()
    except Exception as e:
        logging.warning(f"Logo not found: {e}")

    try:
        output_bytes = build_document(engagement, role, logo_bytes, solution_overviews)  # ← pass roles, not candidates
    except Exception as e:
        logging.error(f"Document generation error: {e}")
        return func.HttpResponse(f"Failed to generate document: {e}", status_code=500)
    

    output_b64 = base64.b64encode(output_bytes).decode("utf-8")
    clean = re.sub(r'[^a-zA-Z0-9 ]', '', resume_filename.rsplit(".", 1)[0]).strip().replace(' ', '_')
    output_filename = f"{clean}_cutResume.docx"

    # Build staffing JSON
    roles_output = [{"requested_role": role.get("title", ""), "candidates": role.get("candidates", [])}]
    staffing_json = build_staffing_json(roles_output)

    return func.HttpResponse(
        json.dumps({
            "filename":     output_filename,
            "file_content": output_b64,
        }),
        mimetype="application/json",
        status_code=200,
    )


def engagement_summary_gpt(proposal_text: str, resumes: list) -> dict:
    resumes_block = ""
    for i, r in enumerate(resumes, 1):
        resumes_block += f"\n--- CANDIDATE {i}: {r['filename']} ---\n{r['text']}\n"

    prompt = f"""
You are an expert IT services engagement analyst, senior staffing specialist, and Australian Public Service workforce classification expert with deep knowledge of the SFIA v8 framework. 

Given the proposal and candidate resumes below, extract the requested information and return in valid JSON format. Highlight contents of the resume candidates which highlight the candidate's suitability for the role.  

Use American English spelling throughout (e.g. 'modernization' not 'modernisation', 'program' not 'programme').
'similar_engagements' is a list of three (3) engagements extracted from the resume that best demonstrate the candidate's alignment with the requirements in the proposal. Extract engagement customer name, description of the engagement and start/end dates if provided.


Return exactly this structure:
{{
    "engagement": {{
        "customer_name": "Full name of the organisation issuing the proposal",
        "industry": "Classify industry type independently. Australian federal agencies → 'Federal Government — [focus]', state agencies → 'State Government — [state]', private → infer e.g. 'Financial Services'",
        "location": "Primary work location of the position(s) as 'City, State'. ACT → 'Canberra, ACT', NSW → 'Sydney, NSW', VIC → 'Melbourne, VIC', QLD → 'Brisbane, QLD'. If no location mentioned, return empty string.",
        "platforms_and_products": ["List of all platforms and products mentioned in the proposal. e.g. 'ServiceNow ITSM', 'SAP', 'Microsoft Azure'. If none are mentioned, return an empty list."],
        "skills_and_capabilities": ["List of the 5 most relevant capabilities, skills, or outcomes that are required and explicitly stated in the proposal. Return one sentence about each - near-verbatim where possible. Do not infer or invent."],
        "engagement_type": "e.g. Assessment, Implementation, Managed Services, Advisory",
        "complexity_indicators": {{
            "size": "Estimate the size of the project the candidate would be working on",
            "timeframe": "The timeframe of the project if mentioned, otherwise return empty string",
            "risk_profile": "Low risk, Medium risk or High risk"
        }}
    }},
    "role": {{
        "title": "Role title only, no clearance e.g. 'Solution Architect', 'Delivery Lead'",
        "location": "Location or timezone requirement e.g. 'Adelaide, SA'. If not mentioned, return 'Not specified'.",
        "clearance": "Security clearance e.g. 'NV1', 'Baseline'. If not mentioned, return 'Not specified'.",
        "languages": "A list of one or more preferred languages e.g. 'Arabic'. If not mentioned, return 'Not specified'.",
        "candidates": [
            {{
                "name": "Full name",
                "personal_id": "ID, if stated",
                "email": "Email address",
                "match_score": "A percentage 0-100 representing how well the candidate aligns with the requirements in the proposal. Be critical and realistic.",
                "fit_explanation": "Explain in as much detail as possible why that match_score was awarded. Do not use subjective or evaluative language such as 'excellent fit'. Only state verifiable facts drawn directly from the resume and proposal. Use formal, professional language throughout. Do not use possessive. If the candidate aligns with respect to the proposal's clearance, language or location requireements, say so.",
                "current_role_title": "Most recent job title",
                "location": "City, State or Not specified",
                "clearance": "e.g. NV1 or null. Return empty string if not specified.",
                "skills_and_capabilities": ["List of the candidate's skills, capabilities, platform experience, knowledge of third-party services, or outcomes that match those required in the proposal. Match by meaning and in practice."],
                "primary_platforms": ["List of platforms and technologies the candidate has significant experience with."],
                "capability_match": ["Items from the proposal's skills_and_capabilities list that this candidate demonstrably matches. Match by meaning not exact wording. Only include genuine matches. Do not invent."],
                "similar_engagements": [
                    {{
                        "customer_name": "Organization or agency name",
                        "description": "One sentence describing the work and why it aligns with the current proposal requirements. Give as much detail and be as specific as possible.",
                        "date": "Date the engagement started and ended, if found, else null"
                    }}
                ],
                "aps_equivalent": {{
                    "classification": "APS band string e.g. 'EL1'. Use one of: APS1, APS2, APS3, APS4, APS5, APS6, EL1, EL2, SES Band 1, SES Band 2, SES Band 3. Base on scope of accountability, autonomy, stakeholder complexity and leadership — NOT job title alone. Private-sector and contractor roles must be mapped using role context not title.",
                    "confidence": "One of: 'clear' (strong evidence firmly places candidate at one level), 'boundary' (credible indicators for two adjacent levels), 'estimated' (insufficient detail to assess with confidence)",
                    "boundary_notes": "Required if confidence is 'boundary' — state which two levels are in play and what evidence supports each. Otherwise null.",
                    "aps_stream": "Most relevant APS work stream e.g. 'ICT / Programme Delivery', 'Policy', 'Corporate', 'Procurement', 'Data and Analytics'",
                    "rationale": "Detailed paragraph assessing the APS equivalent. Cover seniority and autonomy, stakeholder complexity, scope of accountability, and evidence from specific roles. Write in third person using candidate's first name. Reference actual roles, clients and outputs from the resume."
                }},
                "sfia": {{
                    "sfia_primary_level": "Integer 1-7 representing the candidate's overall dominant SFIA level",
                    "sfia_primary_skill_code": "4-letter code of the candidate's single strongest or most-evidenced SFIA skill e.g. 'PRMG'",
                    "sfia_level_rationale": "Paragraph explaining why the primary level was assigned. Reference specific roles and outputs. Write in third person using candidate's first name.",
                    "sfia_codes": [
                        {{
                            "skill_code": "Official 4-letter SFIA skill code e.g. 'PRMG'. Only include codes with at least two concrete pieces of evidence from the resume. Do not infer from job titles alone.",
                            "skill_title": "Official SFIA skill title e.g. 'Programme management'",
                            "level": "Integer 1-7 for this specific skill, based on demonstrated behaviours not assumed seniority",
                            "skills": ["At least 3 specific skills or evidence items from the resume for this code — no exceptions"]
                        }}
                    ]
                }}
            }}
        ]
    }}
}}

The candidates array must contain only full names, ranked best match first.
Return no more than 5 names. If fewer than 5 resumes exist, return as many as are available.

PROPOSAL:
{proposal_text}

RESUMES:
{resumes_block}
"""

    headers = {
        "Content-Type": "application/json",
        "api-key":      os.environ.get("AZURE_OPENAI_API_KEY")
    }

    body = {
        "messages":   [{"role": "user", "content": prompt}],
        "max_tokens": 16000,
        "temperature": 0
    }

    response = requests.post(
        "https://taniasagent1-resource.cognitiveservices.azure.com/openai/deployments/gpt-4o/chat/completions?api-version=2025-01-01-preview",
        headers=headers,
        json=body
    )

    response_json = response.json()
    logging.info(f"Finish reason: {response_json['choices'][0]['finish_reason']}")
    logging.info(f"Prompt tokens: {response_json['usage']['prompt_tokens']}")
    logging.info(f"Completion tokens: {response_json['usage']['completion_tokens']}")
    response_text = response_json["choices"][0]["message"]["content"].strip()

    #response_text = response.json()["choices"][0]["message"]["content"].strip()
    response_text = re.sub(r"^```(?:json)?\s*", "", response_text)
    response_text = re.sub(r"\s*```$",           "", response_text)
    print(f"RAW LENGTH: {len(response_text)}")
    print(response_text[-500:])
    return json.loads(response_text)

    
# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENT BUILDER
# ─────────────────────────────────────────────────────────────────────────────

def build_document(engagement: dict, role: dict, logo_bytes: bytes | None, solution_overviews: dict = {}) -> bytes:
    doc = Document()
    # ── Page setup: A4, narrow margins ──────────────────────────────────────
    section               = doc.sections[0]
    section.page_width    = Mm(210)
    section.page_height   = Mm(297)
    section.top_margin    = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin   = Cm(1.8)
    section.right_margin  = Cm(1.8)
    section.header_distance = Cm(2)

    BLUE_MID  = RGBColor(0x00, 0x00, 0x00)
    GREY_TEXT = RGBColor(0x33, 0x33, 0x33)

    style = doc.styles['Normal']
    style.font.name = "Aptos"
    style.paragraph_format.space_after = Pt(0)   # add this
    style.paragraph_format.space_before = Pt(0)

    # ── Helpers ──────────────────────────────────────────────────────────────

    def add_logo_to_header(doc, candidate_name=""):
        section = doc.sections[0]
        header = section.header
        p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Mm(-10)
        p.paragraph_format.space_after = Mm(5)
        if logo_bytes:
            #p.add_run().add_picture(io.BytesIO(logo_bytes), width=Mm(185))
            brightened_logo = darken_image(logo_bytes, brightness=1.5)
            p.add_run().add_picture(io.BytesIO(brightened_logo), width=Mm(185))
        else:
            r = p.add_run("[ LOGO ]")
            r.bold = True
              

    def spacing(p, before=0, after=0):
        p.paragraph_format.space_before = Pt(before / 20)
        p.paragraph_format.space_after  = Pt(after  / 20)

    def add_field(label: str, value, after=80, font_size=Pt(11)):
        if not value:
            return
        if isinstance(value, list):
            value_str = ", ".join(str(v) for v in value if v)
        elif isinstance(value, dict):
            value_str = "; ".join(f"{k}: {v}" for k, v in value.items() if v)
        else:
            value_str = str(value)
        if not value_str.strip():
            return
        p = doc.add_paragraph()
        spacing(p, before=0, after=after)
        r1 = p.add_run(f"{label}:  ")
        #r1.bold           = True
        r1.font.size      = font_size
        r1.font.color.rgb = BLUE_MID
        r2 = p.add_run(value_str)
        r2.font.size      = font_size
        r2.font.color.rgb = GREY_TEXT

    def add_item(value):
        if not value:
            return
        if isinstance(value, list):
            value_str = ", ".join(str(v) for v in value if v)
        elif isinstance(value, dict):
            value_str = "; ".join(f"{k}: {v}" for k, v in value.items() if v)
        else:
            value_str = str(value)
        if not value_str.strip():
            return
        p = doc.add_paragraph()
        spacing(p, before=0, after=0)
        r = p.add_run(value_str)
        r.font.size      = Pt(11)
        r.bold           = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    def add_sub_heading(text: str):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.bold           = False
        r.font.size      = Pt(11)
        r.bold      = True
        r.font.color.rgb = BLUE_MID
        spacing(p, before=80, after=70)
        p.paragraph_format.keep_with_next = True
        return p
    
    def darken_image(image_bytes: bytes, brightness: float = 3.0) -> bytes:
        img = Image.open(io.BytesIO(image_bytes)).convert("RGBA")
        enhancer = ImageEnhance.Brightness(img)
        darkened = enhancer.enhance(brightness)
        buf = io.BytesIO()
        darkened.save(buf, format="PNG")
        return buf.getvalue()

    # Get candidate name first
    candidate = role.get("candidates", [])[0] if role.get("candidates") else {}
    name = candidate.get("name", "Unknown")
    add_logo_to_header(doc, name)

    # Candidate name as main title - BEFORE engagement summary
    candidate = role.get("candidates", [])[0] if role.get("candidates") else {}
    name = candidate.get("name", "Unknown")
    name_p = doc.add_paragraph()
    name_r = name_p.add_run(name)
    name_r.bold           = True
    name_r.font.size      = Pt(20)
    name_r.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    spacing(name_p, before=20, after=300)

    # Engagement Summary heading
    eng_p = doc.add_paragraph()
    eng_r = eng_p.add_run("Engagement Summary")
    eng_r.bold           = True
    eng_r.font.size      = Pt(14)
    eng_r.font.color.rgb = RGBColor(0, 0, 0)
    spacing(eng_p, before=0, after=80)


    # ════════════════════════════════════════════════════════════════════════
    # PAGE 1 — Engagement Summary
    # ════════════════════════════════════════════════════════════════════════

    add_item(engagement.get("customer_name"))
    add_item(engagement.get("industry"))
    add_item(engagement.get("location"))
    add_item(f'{engagement.get("engagement_type", "")} Engagement')

    doc.add_paragraph()
    complexity = engagement.get("complexity_indicators", {})
    if complexity:
        add_sub_heading("Complexity Indicators")
        add_field("Size",         complexity.get("size"),         after=0, font_size=Pt(11))
        add_field("Timeframe",    complexity.get("timeframe"),    after=0, font_size=Pt(11))
        add_field("Risk Profile", complexity.get("risk_profile"), after=0, font_size=Pt(11))    

    doc.add_paragraph()

    platforms_and_products = [c for c in engagement.get("platforms_and_products", []) if c and c != "Not specified"]
    add_sub_heading("Platforms and Products Required")
    if platforms_and_products:
        for plat in platforms_and_products:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            spacing(p, before=0, after=20)
            r = p.add_run(f"• {plat}")
            r.font.size      = Pt(11)
            r.font.color.rgb = GREY_TEXT
    else:
        p = doc.add_paragraph()
        spacing(p, before=0, after=20)
        r = p.add_run("None specified")
        r.font.size      = Pt(11)
        r.font.color.rgb = GREY_TEXT

    doc.add_paragraph()

    required_capabilities = [c for c in engagement.get("skills_and_capabilities", []) if c and c != "Not specified"]
    if required_capabilities:
        add_sub_heading("Critical Required Capabilities")
        for cap in required_capabilities:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            spacing(p, before=0, after=20)
            r = p.add_run(f"• {cap}")
            r.font.size      = Pt(11)
            r.font.color.rgb = GREY_TEXT

    doc.add_paragraph()

    # Role summary
    add_sub_heading("Position")
    for label, key in [("Title", "title"), ("Location", "location"), ("Clearance", "clearance"), ("Languages", "languages")]:
        p = doc.add_paragraph()
        spacing(p, before=0, after=20)
        p.paragraph_format.keep_with_next = True
        if label == "Title":
            r = p.add_run(f"{label}: {role.get(key, 'Not specified')}")
        else:
            p.paragraph_format.left_indent = Cm(0.5)
            r = p.add_run(f"• {label}: {role.get(key, 'Not specified')}")
        r.font.size      = Pt(10.5)
        r.font.color.rgb = GREY_TEXT

    doc.add_paragraph()

    # ════════════════════════════════════════════════════════════════════════
    # CANDIDATE PAGES
    # ════════════════════════════════════════════════════════════════════════

    candidates = role.get("candidates", [])

    for i, candidate in enumerate(candidates):
        doc.add_page_break()
        
        # Candidate name as main title
        name = candidate.get("name", "Unknown")
        name_p = doc.add_paragraph()
        name_r = name_p.add_run(name) 
        name_r.bold           = True
        name_r.font.size      = Pt(20)
        name_r.font.color.rgb = RGBColor(0, 0, 0)
        spacing(name_p, before=0, after=150)

        # Role title
        role_p = doc.add_paragraph()
        role_r = role_p.add_run(f"Position requested: {role.get('title', '')}")
        role_r.bold          = True
        role_r.font.size     = Pt(14)
        role_r.font.color.rgb = RGBColor(0, 0, 0)
        spacing(role_p, before=150, after=200)

        # Meta fields
        score = candidate.get("match_score")
        for label, value in [
            ("Match score",     f"{score}%" if score else None),
            ("Current position", candidate.get("current_role_title")),
            ("Located",          candidate.get("location")),
            ("Personal ID",      candidate.get("personal_id")),
            ("Email",            candidate.get("email")),
            ("Clearance",        candidate.get("clearance")),
        ]:
            if not value:
                continue
            meta_p = doc.add_paragraph()
            meta_r = meta_p.add_run(f"{label}: {value}")
            meta_r.font.size      = Pt(11)
            meta_r.bold           = False
            meta_r.font.color.rgb = BLUE_MID
            meta_p.paragraph_format.keep_with_next = True if label != "Clearance" else False
            spacing(meta_p, before=0 if label != "Match score" else 160, after=10)

        # Fit explanation
        if candidate.get("fit_explanation"):
            fit_p = doc.add_paragraph()
            fit_r = fit_p.add_run(candidate["fit_explanation"])
            #fit_r.italic         = True
            fit_r.font.size      = Pt(11)
            fit_r.font.color.rgb = GREY_TEXT
            spacing(fit_p, before=160, after=80)

        doc.add_paragraph()

        # Skills and Capabilities
        candidate_caps = [c for c in candidate.get("skills_and_capabilities", []) if c and c != "Not specified"]
        if candidate_caps:
            add_sub_heading("Skills and Capabilities")
            for k in candidate_caps:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.5)
                spacing(p, before=0, after=20)
                r = p.add_run(f"• {k}")
                r.font.size      = Pt(11)
                r.font.color.rgb = GREY_TEXT

        doc.add_paragraph()

        # Similar engagements
        engagements = candidate.get("similar_engagements", [])
        if engagements:
            add_sub_heading("Similar Engagements")
            for eng in engagements:
                date     = f" ({eng.get('date', '')})" if eng.get("date") else ""
                customer = eng.get("customer_name", "")
                desc     = eng.get("description", "")

                p = doc.add_paragraph()
                spacing(p, before=0, after=20)
                p.paragraph_format.left_indent = Cm(0.5)
                r1 = p.add_run(f"• {customer}{date}")
                r1.font.size      = Pt(11)
                r1.font.color.rgb = GREY_TEXT

                p = doc.add_paragraph()
                spacing(p, before=0, after=120)
                p.paragraph_format.left_indent = Cm(1)
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.keep_together = True
                r2 = p.add_run(desc)
                r2.font.size      = Pt(11)
                r2.font.color.rgb = GREY_TEXT

        doc.add_paragraph()

        # APS Equivalent
        aps = candidate.get("aps_equivalent", {})
        if aps:
            add_sub_heading("APS Equivalent: ")

            p = doc.add_paragraph()
            spacing(p, before=0, after=60)
            p.paragraph_format.left_indent = Cm(0.5)
            r1 = p.add_run(f"{aps.get('classification', '')}   {aps.get('aps_stream', '')}")
            r1.font.size      = Pt(11)
            r1.font.color.rgb = GREY_TEXT

            rationale = aps.get("rationale", "")
            boundary  = aps.get("boundary_notes", "")
            if boundary and str(boundary).lower() != "null":
                rationale = f"{rationale} {boundary}".strip()
            if rationale:
                p = doc.add_paragraph()
                spacing(p, before=0, after=60)
                p.paragraph_format.left_indent = Cm(0.5)
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.keep_together = True
                r = p.add_run(rationale)
                r.font.size      = Pt(11)
                r.font.color.rgb = GREY_TEXT

        doc.add_paragraph()

        # SFIA
        sfia = candidate.get("sfia", {})
        if sfia:
            add_sub_heading("SFIA Assessment")

            if sfia.get("sfia_level_rationale"):
                p = doc.add_paragraph()
                spacing(p, before=0, after=150)
                p.paragraph_format.left_indent = Cm(0.5)
                r = p.add_run(sfia.get("sfia_level_rationale", ""))
                r.font.size      = Pt(11)
                r.font.color.rgb = GREY_TEXT

            for skill in sfia.get("sfia_codes", []):
                p = doc.add_paragraph()
                spacing(p, before=0, after=40)
                p.paragraph_format.left_indent = Cm(0.5)
                r1 = p.add_run(f"{skill.get('skill_code', '')}  ({skill.get('skill_title', '')}) - Level {skill.get('level', '')}")
                r1.font.size      = Pt(11)
                r1.font.color.rgb = GREY_TEXT

                evidence_list = skill.get("skills", [])
                for j, evidence in enumerate(evidence_list):
                    p = doc.add_paragraph(style="List Bullet")
                    after_space = 120 if j == len(evidence_list) - 1 else 20
                    spacing(p, before=0, after=after_space)
                    p.paragraph_format.left_indent       = Cm(1.5)
                    p.paragraph_format.first_line_indent = Cm(-0.25)
                    r = p.add_run(evidence)
                    r.font.size      = Pt(10)
                    r.font.color.rgb = GREY_TEXT



# ════════════════════════════════════════════════════════════════════
# SOLUTION OVERVIEW PAGE
# ════════════════════════════════════════════════════════════════════

        overview_text = solution_overviews.get(candidate.get("name", ""), "")
        if overview_text:
            doc.add_page_break()

            # Title: Solution Overview — 20pt bold
            title_p = doc.add_paragraph()
            title_r = title_p.add_run("Solution Overview")
            title_r.bold           = True
            title_r.font.size      = Pt(20)
            title_r.font.color.rgb = RGBColor(0, 0, 0)
            spacing(title_p, before=0, after=200)

            # Subheading: Why [Name] is the Solution — 14pt italic
            sub_p = doc.add_paragraph()
            sub_r = sub_p.add_run(f"{candidate.get('name', '')} and xAmplify deliver for {engagement.get('customer_name', '')}")
            sub_r.bold           = True
            sub_r.font.size      = Pt(14)
            sub_r.font.color.rgb = GREY_TEXT
            spacing(sub_p, before=0, after=320)

            # Parse the GPT response by SECTION labels
            section_labels = {
                "PROBLEM_STATEMENT":        "Problem Statement",
                "PROPOSED_APPROACH":        "Proposed Approach",
                "ARCHITECTURE_SUMMARY":     "Architecture Summary",
                "KEY_CAPABILITIES":         "Key Capabilities",
                "ASSUMPTIONS_AND_CONSTRAINTS": "Assumptions and Constraints",
                "OUT_OF_SCOPE":             "Out of Scope",
                "VALUE_PROPOSITION":        f"Why {candidate.get('name', '')}?",
                "ALIGNMENT_BULLETS":        f"How {candidate.get('name', '').split()[0]} addresses your solution needs",
            }

            # Split response into sections
            parts = re.split(r'SECTION:\s*([A-Z_]+)', overview_text)
            # parts = ['', 'PROBLEM_STATEMENT', 'content...', 'PROPOSED_APPROACH', 'content...', ...]
            sections = {}
            for idx in range(1, len(parts) - 1, 2):
                key     = parts[idx].strip()
                content = parts[idx + 1].strip()
                sections[key] = content

            for key, display_label in section_labels.items():
                content = sections.get(key, "")
                if not content:
                    continue

                # Section heading
                add_sub_heading(display_label)

                if key == "ALIGNMENT_BULLETS":
                    # Each line becomes a bullet
                    bullets = [line.strip("•–- ").strip() for line in content.splitlines() if line.strip()]
                    for bullet in bullets:
                        p = doc.add_paragraph()
                        p.paragraph_format.left_indent = Cm(0.5)
                        spacing(p, before=0, after=60)
                        r = p.add_run(f"• {bullet}")
                        r.font.size      = Pt(11)
                        r.font.color.rgb = GREY_TEXT
                else:
                    # Prose paragraph
                    p = doc.add_paragraph()
                    p.paragraph_format.left_indent = Cm(0.5)
                    spacing(p, before=0, after=80)
                    r = p.add_run(content)
                    r.font.size      = Pt(11)
                    r.font.color.rgb = GREY_TEXT

                if key != "ALIGNMENT_BULLETS":
                    doc.add_paragraph()         

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue() 


# #####################################################################
# SOLUTION OVERVIEW
# #####################################################################

def solution_overview_gpt(engagement: dict, candidate: dict, proposal_text: str) -> str:
    first_name = candidate.get("name", "The candidate").split()[0]
    candidate_name = candidate.get("name", "The candidate")
    customer_name = engagement.get("customer_name", "the client")

    prompt = f"""
You are a senior bid writer specialising in Australian IT services proposals.

Using the structured engagement data, candidate data, and original proposal below, write a 
'Solution Overview' page to be appended after the candidate's rewritten resume.

Write in third person using the candidate's first name ({first_name}).
Use American English spelling throughout (e.g. 'modernization', 'program').
Do not use subjective language like 'passionate', 'excellent', 'dynamic', or 'leverage'.
Be specific. Draw only on facts present in the data. Do not fabricate.
Make the candidate shine by drawing intelligent connections between their history and the client's needs.

Return ONLY the plain text content, section by section, using the exact labels below.
Do not include markdown, bullet symbols, or formatting characters — 
those will be applied by the document builder.

SECTION: PROBLEM_STATEMENT
One concise paragraph. What does {customer_name} need? 
Be specific about the business problem, not just the role title.
Draw from the proposal text and engagement data.

SECTION: PROPOSED_APPROACH
One paragraph. How will {first_name} solve this problem?
Reference their actual methodology, experience, and platforms where relevant.
Platforms in scope: {', '.join(engagement.get('platforms_and_products', [])) or 'not specified'}.

SECTION: ARCHITECTURE_SUMMARY
One paragraph. Describe the key components, delivery model, and platforms involved.
Engagement type: {engagement.get('engagement_type', '')}.
Size: {engagement.get('complexity_indicators', {}).get('size', '')}.
Timeframe: {engagement.get('complexity_indicators', {}).get('timeframe', 'not specified')}.

SECTION: KEY_CAPABILITIES
One paragraph written from the client's perspective — what will they receive?
Draw from these matched capabilities: {'; '.join(candidate.get('capability_match', []))}.

SECTION: ASSUMPTIONS_AND_CONSTRAINTS
One paragraph of reasonable assumptions about the engagement environment, access, 
clearance requirements, and timeframe. 
Clearance required: {candidate.get('clearance') or 'not specified'}.
Location: {engagement.get('location') or 'not specified'}.
Timeframe: {engagement.get('complexity_indicators', {}).get('timeframe', 'not specified')}.

SECTION: OUT_OF_SCOPE
One paragraph. Based on the proposal, what does this engagement NOT cover?
Be specific and realistic — not generic.

SECTION: VALUE_PROPOSITION
Two to three sentences maximum. Factual, confident. 
Why is {first_name} the right choice for {customer_name}?
Reference APS equivalent ({candidate.get('aps_equivalent', {}).get('classification', '')}), 
SFIA level ({candidate.get('sfia', {}).get('sfia_primary_level', '')}), 
and match score ({candidate.get('match_score', '')}%).

SECTION: ALIGNMENT_BULLETS
Write 6 to 8 bullet points (one per line, no bullet character).
Each bullet shows specifically how {first_name}'s background maps to a proposal requirement.
Draw from:
- Similar engagements: {json.dumps(candidate.get('similar_engagements', []))}
- Capability matches: {'; '.join(candidate.get('capability_match', []))}
- Skills: {'; '.join(candidate.get('skills_and_capabilities', []))}
- Fit explanation: {candidate.get('fit_explanation', '')}
Be creative with limited information. Every bullet must be grounded in fact.

--- ENGAGEMENT DATA ---
{json.dumps(engagement, indent=2)}

--- CANDIDATE DATA ---
{json.dumps(candidate, indent=2)}

--- ORIGINAL PROPOSAL (excerpt) ---
{proposal_text[:3000]}
"""

    headers = {
        "Content-Type": "application/json",
        "api-key": os.environ.get("AZURE_OPENAI_API_KEY")
    }
    body = {
        "messages": [{"role": "user", "content": prompt}],
        "max_tokens": 4000,
        "temperature": 0.3   # slight creativity for persuasive writing
    }
    response = requests.post(
        "https://taniasagent1-resource.cognitiveservices.azure.com/openai/deployments/gpt-4o/chat/completions?api-version=2025-01-01-preview",
        headers=headers,
        json=body
    )
    return response.json()["choices"][0]["message"]["content"].strip()










         
        
    