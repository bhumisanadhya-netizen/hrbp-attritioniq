from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document()

# ── Styles ──────────────────────────────────────────────────────────────────

def set_font(run, size=11, bold=False, color=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)

def add_heading(doc, text, level=1, color=(31, 73, 125)):
    p = doc.add_heading(text, level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in p.runs:
        run.font.color.rgb = RGBColor(*color)
    return p

def add_para(doc, text, bold=False, size=11):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_font(run, size=size, bold=bold)
    return p

def add_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Light Grid Accent 1'
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = h
        for run in hdr_cells[i].paragraphs[0].runs:
            run.font.bold = True
    for row_data in rows:
        row_cells = table.add_row().cells
        for i, val in enumerate(row_data):
            row_cells[i].text = val
    doc.add_paragraph()

# ── Cover ────────────────────────────────────────────────────────────────────

doc.add_paragraph()
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run("Attrition Risk Management\nHRBP Playbook")
run.font.size = Pt(24)
run.font.bold = True
run.font.color.rgb = RGBColor(31, 73, 125)

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
run2 = sub.add_run("Prepared for: Bhumika Sanadhya | HR Business Partner, Tredence")
run2.font.size = Pt(12)
run2.font.color.rgb = RGBColor(89, 89, 89)

doc.add_paragraph()
doc.add_page_break()

# ── Section 1: Employee Scenarios ───────────────────────────────────────────

add_heading(doc, "Section 1: Attrition Risk Scenarios", level=1)
add_para(doc, "Three realistic employee scenarios illustrating Low, Medium, and High attrition risk, with behavioral signals, risk scoring, and HRBP interventions.", size=11)
doc.add_paragraph()

# -- Scenario A
add_heading(doc, "Scenario A — Arjun Sharma | Senior Software Engineer | Tenure: 3.5 years", level=2, color=(0, 112, 192))
add_para(doc, "Risk Level: LOW    |    Risk Score: 2 / 10    |    Classification: Salvageable", bold=True)
doc.add_paragraph()

add_heading(doc, "Context", level=3, color=(68, 68, 68))
add_para(doc, "Consistently high performer, recently promoted to Senior Engineer, works on a flagship product, has a strong mentor relationship with his manager.")

add_heading(doc, "Behavioral Signals", level=3, color=(68, 68, 68))
add_table(doc,
    ["Signal Area", "Observation"],
    [
        ["Behavior", "Proactively shares updates, volunteers for new projects, mentors juniors"],
        ["Performance", "Meets/exceeds goals consistently, promoted 6 months ago"],
        ["Attendance", "Regular, occasionally works late by choice"],
        ["Engagement", "Active in team offsites, participates in town halls"],
        ["External", "No visible job search signals, LinkedIn not recently updated"],
    ]
)

add_heading(doc, "Top 3 Latent Risk Drivers", level=3, color=(68, 68, 68))
for item in ["Unclear tech lead pathway", "Manager change (if mentor leaves)", "Compensation stagnation post-promotion"]:
    doc.add_paragraph(item, style='List Bullet')

add_heading(doc, "HRBP Interventions", level=3, color=(68, 68, 68))
for item in [
    "Map a clear 12–18 month career path to tech lead with his manager",
    "Recognize publicly in team forums to reinforce belonging",
    "Schedule a 6-month check-in to revisit growth goals"
]:
    doc.add_paragraph(item, style='List Number')

add_heading(doc, "Follow-up Questions", level=3, color=(68, 68, 68))
for q in [
    "Where do you see yourself in 2 years — still at Tredence or open to exploring?",
    "Is there anything that would make you consider leaving, even hypothetically?"
]:
    doc.add_paragraph(q, style='List Bullet')

doc.add_paragraph()

# -- Scenario B
add_heading(doc, "Scenario B — Priya Nair | Business Analyst | Tenure: 1.8 years", level=2, color=(255, 153, 0))
add_para(doc, "Risk Level: MEDIUM    |    Risk Score: 6 / 10    |    Classification: Needs Immediate Intervention", bold=True)
doc.add_paragraph()

add_heading(doc, "Context", level=3, color=(68, 68, 68))
add_para(doc, "Strong individual contributor, no promotion yet, feels her work isn't being recognized. Manager is stretched thin with 12 direct reports.")

add_heading(doc, "Behavioral Signals", level=3, color=(68, 68, 68))
add_table(doc,
    ["Signal Area", "Observation"],
    [
        ["Behavior", "Quieter in meetings, stopped volunteering for cross-functional work"],
        ["Performance", "Deliverables on time but quality has slightly dipped"],
        ["Attendance", "3 unplanned leaves in 6 weeks"],
        ["Engagement", "Skipped last two team socials, disengaged in town halls"],
        ["External", "Updated LinkedIn headline last month; new recruiter connections"],
    ]
)

add_heading(doc, "Top 3 Risk Drivers", level=3, color=(68, 68, 68))
for item in ["Stagnation — no promotion in nearly 2 years", "Manager bandwidth — she doesn't feel seen or coached", "Recognition deficit — effort not acknowledged"]:
    doc.add_paragraph(item, style='List Bullet')

add_heading(doc, "HRBP Interventions", level=3, color=(68, 68, 68))
for item in [
    "Facilitate a structured career conversation between Priya and her manager within 2 weeks",
    "Assign her a visible, cross-functional project to reignite engagement",
    "Explore if a lateral move could re-energize her"
]:
    doc.add_paragraph(item, style='List Number')

add_heading(doc, "Follow-up Questions", level=3, color=(68, 68, 68))
for q in [
    "What would make you feel more excited coming to work on Monday mornings?",
    "Have you had a conversation with your manager about what's next for you?",
    "Are you currently exploring opportunities outside Tredence?"
]:
    doc.add_paragraph(q, style='List Bullet')

doc.add_paragraph()

# -- Scenario C
add_heading(doc, "Scenario C — Rohit Verma | Senior Consultant | Tenure: 4.2 years", level=2, color=(192, 0, 0))
add_para(doc, "Risk Level: HIGH    |    Risk Score: 9 / 10    |    Classification: Likely to Exit", bold=True)
doc.add_paragraph()

add_heading(doc, "Context", level=3, color=(68, 68, 68))
add_para(doc, "High performer for 3 years, recently lost out on a promotion to an external hire, vocal about workload concerns, team dynamics have deteriorated.")

add_heading(doc, "Behavioral Signals", level=3, color=(68, 68, 68))
add_table(doc,
    ["Signal Area", "Observation"],
    [
        ["Behavior", "Minimal participation, terse in emails, visibly disengaged"],
        ["Performance", "Missed two deadlines last month for the first time in his tenure"],
        ["Attendance", "2 uncommunicated WFH days; frequently logs off early"],
        ["Engagement", "Stopped knowledge-sharing; submitted bare-minimum appraisal inputs"],
        ["External", "LinkedIn activity spiked — recruiter connections, Open to Work enabled"],
    ]
)

add_heading(doc, "Top 3 Risk Drivers", level=3, color=(68, 68, 68))
for item in [
    "Promotion passed over for external hire — felt unfair and demoralizing",
    "No timely HRBP or manager intervention after the incident",
    "Burnout compounding — workload + loss of motivation"
]:
    doc.add_paragraph(item, style='List Bullet')

add_heading(doc, "HRBP Interventions", level=3, color=(68, 68, 68))
for item in [
    "Immediate stay conversation — acknowledge the situation directly",
    "Explore compensation correction or role expansion as a retention lever",
    "Loop in senior leadership to personally reinforce his value"
]:
    doc.add_paragraph(item, style='List Number')

add_heading(doc, "Follow-up Questions", level=3, color=(68, 68, 68))
for q in [
    "I know the promotion decision was disappointing — how are you feeling about it now?",
    "Is there something specific that would change your mind about staying?",
    "Have you already started exploring other opportunities?"
]:
    doc.add_paragraph(q, style='List Bullet')

doc.add_page_break()

# ── Section 2: Risk Dashboard ────────────────────────────────────────────────

add_heading(doc, "Section 2: Consolidated Risk Dashboard", level=1)
add_table(doc,
    ["Employee", "Role", "Tenure", "Risk Score", "Classification", "Action Window"],
    [
        ["Arjun Sharma", "Sr. Software Engineer", "3.5 yrs", "2 / 10", "Salvageable", "60 days"],
        ["Priya Nair", "Business Analyst", "1.8 yrs", "6 / 10", "Needs Immediate Intervention", "2 weeks"],
        ["Rohit Verma", "Sr. Consultant", "4.2 yrs", "9 / 10", "Likely to Exit", "48–72 hours"],
    ]
)

add_heading(doc, "Risk Score Key", level=2, color=(68, 68, 68))
add_table(doc,
    ["Score Range", "Classification", "What It Means"],
    [
        ["1 – 3", "Salvageable", "Stable. Proactive engagement is enough. No urgency."],
        ["4 – 6", "Needs Immediate Intervention", "Drifting. Structured action within 1–2 weeks required."],
        ["7 – 10", "Likely to Exit", "Exit process likely started. Coordinated senior-level response needed now."],
    ]
)

doc.add_page_break()

# ── Section 3: Pre-Exit Behavioral Patterns ──────────────────────────────────

add_heading(doc, "Section 3: Pre-Exit Behavioral Patterns", level=1)
add_para(doc, "What employees do BEFORE leaving vs. AFTER deciding to leave.")
doc.add_paragraph()

add_heading(doc, "Phase 1 — Disengagement Begins (Employee is considering leaving)", level=2, color=(255, 153, 0))
for item in [
    "Goes quiet in meetings — stops contributing ideas",
    "Withdraws from informal interactions (team lunches, socials, chat groups)",
    "Takes more unplanned leaves than usual",
    "Updates LinkedIn profile (headline, skills, Open to Work)",
    "Produces adequate work but lacks prior initiative",
    "Stops asking for feedback or showing interest in career growth",
]:
    doc.add_paragraph(item, style='List Bullet')

doc.add_paragraph()
add_heading(doc, "Phase 2 — Decision Made (Employee has mentally left)", level=2, color=(192, 0, 0))
for item in [
    "Becomes transactional — does what's asked, nothing more",
    "Stops building relationships or investing in team dynamics",
    "Misses deadlines or drops quality — work is no longer a priority",
    "Openly expresses frustration or makes cynical comments",
    "Begins informally offboarding knowledge",
    "Response time on messages slows significantly",
    "Actively interviews — noticeable gaps in availability, sudden half-days",
]:
    doc.add_paragraph(item, style='List Bullet')

doc.add_paragraph()
add_para(doc, "The Critical HRBP Window: The gap between Phase 1 and Phase 2 is your intervention window — usually 4–8 weeks. Once an employee has an offer in hand, retention drops below 20%.", bold=True)

doc.add_page_break()

# ── Section 4: New HRBP Playbook ─────────────────────────────────────────────

add_heading(doc, "Section 4: Starting From Zero — The New HRBP Playbook", level=1)
add_para(doc, "A step-by-step guide for an HRBP joining a new organisation with no existing data.")
doc.add_paragraph()

phases = [
    ("Phase 1: Before You Talk to Anyone (Week 1)", [
        "Get headcount data by team, tenure, level, and location",
        "Pull last 6–12 months of attrition data (who left, when, which team)",
        "Review any existing engagement survey results",
        "Study performance distribution from the last appraisal cycle",
        "Speak to your predecessor — identify hot zones, manager reputations, informal leaders",
        "Understand the business context: growth, restructuring, new leadership",
    ]),
    ("Phase 2: Plan Your Connect Strategy (End of Week 1)", [
        "Prioritise teams with highest attrition first",
        "Then: teams going through change (new manager, restructuring, rapid growth)",
        "Then: high performers and high-potential employees",
        "Then: employees with 18–30 months tenure (classic flight risk window)",
        "Set a cadence: 4–6 connects per day in your first month",
        "Always tell employees upfront: this is not a performance discussion",
    ]),
    ("Phase 3: The First Connect (Weeks 2–4)", [
        "Open with: 'There are no wrong answers — I'm here to understand, not evaluate.'",
        "Ask about role clarity, workload, manager relationship, recognition, growth, stress",
        "Always close with: 'Is there anything you wanted to say but held back?'",
        "Note energy level, hesitations, topics they avoided, gut feel risk rating",
        "Write your observations within 30 minutes of every connect",
    ]),
    ("Phase 4: Building Patterns (Month 2–3)", [
        "After 15–20 connects, look for themes across teams",
        "Same complaints from different teams = systemic issue",
        "One manager's name appearing repeatedly = manager problem",
        "Multiple people from one team citing workload/unclear goals = team health issue",
        "Track in a simple Excel: Employee, Team, Manager, Tenure, Risk Score, Top Concern",
    ]),
    ("Phase 5: From Observations to Action", [
        "Multiple people citing same manager → Manager coaching conversation",
        "High attrition despite good pay → Investigate culture/workload/team dynamics",
        "High performers not seeing growth → Career path visibility with business",
        "New joiners (<6 months) feeling lost → Fix onboarding with buddy system",
        "People feel unrecognised → Propose recognition ritual or program",
    ]),
]

for title, bullets in phases:
    add_heading(doc, title, level=2, color=(31, 73, 125))
    for b in bullets:
        doc.add_paragraph(b, style='List Bullet')
    doc.add_paragraph()

add_heading(doc, "Core Connect Questions", level=2, color=(68, 68, 68))
add_table(doc,
    ["#", "Question", "What You're Listening For"],
    [
        ["1", "Tell me about your role — what does your day-to-day look like?", "Clarity of role, workload reality"],
        ["2", "What's going well for you right now?", "What anchors them here"],
        ["3", "What's one thing you'd change if you could?", "First layer of frustration"],
        ["4", "How's your relationship with your manager?", "Manager trust — #1 attrition driver"],
        ["5", "Do you feel your work is recognised?", "Visibility and appreciation"],
        ["6", "Where do you see yourself in the next 1–2 years?", "Growth ambition and future here"],
        ["7", "Is there anything keeping you up at night about work?", "Stress, insecurity, unspoken conflict"],
        ["8", "What would make you feel more supported?", "Their ask — reveals the gap"],
    ]
)

doc.add_paragraph()
add_heading(doc, "HRBP Mindset", level=2, color=(68, 68, 68))
for item in [
    "You are not there to judge. You are there to understand.",
    "Trust is built slowly and broken instantly. Never share confidences without warning.",
    "Silence is data. 'Everything is fine' + tense body language = note it.",
    "Repeat connects matter more than first ones — people open up over time.",
    "Your credibility is your currency. Follow up on what people share.",
]:
    doc.add_paragraph(item, style='List Bullet')

# ── Save ─────────────────────────────────────────────────────────────────────

output_path = r"C:\Users\Chirag Mewara\Desktop\My Agent_Bhumika\HRBP_Attrition_Playbook.docx"
doc.save(output_path)
print(f"Saved: {output_path}")
