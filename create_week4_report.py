from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

# Run this script from Windows. It creates the requested Week4 folder under:
# C:\Users\sakshi sansuddi\OneDrive\Desktop\yuva tasks
DEST = Path(r"C:\Users\sakshi sansuddi\OneDrive\Desktop\yuva tasks\Week4")
DEST.mkdir(parents=True, exist_ok=True)
OUTPUT = DEST / "Week4_ECP_Change_Management_Training_Plan.docx"

def shade(cell, fill):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(shd)

def cell_text(cell, value, bold=False, size=8.5, color=None):
    cell.text = ""
    run = cell.paragraphs[0].add_run(str(value))
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

doc = Document()
sec = doc.sections[0]
sec.top_margin = Inches(.65); sec.bottom_margin = Inches(.65)
sec.left_margin = Inches(.7); sec.right_margin = Inches(.7)
for name, size, color in [("Title",24,"17365D"),("Heading 1",16,"17365D"),("Heading 2",12,"1F4E79")]:
    s=doc.styles[name]; s.font.name="Calibri"; s.font.size=Pt(size); s.font.bold=True; s.font.color.rgb=RGBColor.from_string(color)
doc.styles["Normal"].font.name="Calibri"; doc.styles["Normal"].font.size=Pt(10)

def para(txt="", style=None): doc.add_paragraph(txt, style)
def head(txt, level=1): doc.add_heading(txt, level)
def tbl(headers, rows):
    t=doc.add_table(rows=1, cols=len(headers)); t.style="Table Grid"; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,h in enumerate(headers):
        cell_text(t.rows[0].cells[i],h,True,9,(255,255,255)); shade(t.rows[0].cells[i],"1F4E79")
    for row in rows:
        cells=t.add_row().cells
        for i,v in enumerate(row):
            cell_text(cells[i],v)
            if len(t.rows)%2==0: shade(cells[i],"EAF1F8")
    doc.add_paragraph()

# Header and footer
h=sec.header.paragraphs[0]; h.text="SAP SUCCESSFACTORS EMPLOYEE CENTRAL PAYROLL | WEEK 4"; h.alignment=WD_ALIGN_PARAGRAPH.RIGHT
for r in h.runs: r.font.size=Pt(8)
f=sec.footer.paragraphs[0]; f.alignment=WD_ALIGN_PARAGRAPH.CENTER
f.add_run("Change Management & User Adoption Plan | ")
field=OxmlElement("w:fldSimple"); field.set(qn("w:instr"),"PAGE"); f._p.append(field)

q=doc.add_paragraph(); q.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=q.add_run("CHANGE MANAGEMENT\\n& USER ADOPTION PLAN"); r.bold=True; r.font.size=Pt(25); r.font.color.rgb=RGBColor(23,54,93)
q=doc.add_paragraph("SAP SuccessFactors Employee Central Payroll"); q.alignment=WD_ALIGN_PARAGRAPH.CENTER
q.runs[0].bold=True; q.runs[0].font.size=Pt(15)
q=doc.add_paragraph("WEEK 4 INTERNSHIP TASK | Version 1.0 | December 2026"); q.alignment=WD_ALIGN_PARAGRAPH.CENTER
para("Purpose: prepare stakeholders, communicate change, train users, support go-live, and measure sustained adoption of SAP SuccessFactors Employee Central Payroll.")
doc.add_page_break()

head("Document Control")
tbl(["Item","Details"],[
["Document title","Week 4 – ECP Change Management and User Adoption Plan"],
["System","SAP SuccessFactors Employee Central Payroll"],
["Owner","Change Management Lead / Project Manager"],
["Version","1.0 | December 2026"],
["Audience","Sponsors, HR, payroll, IT, managers, employees and employee representatives"],
["Status","Planning baseline; validate dates and local requirements before execution"]])
head("Table of Contents")
for x in ["1. Executive Summary","2. Objectives, Scope and Assumptions","3. Research Foundation","4. Change Management Strategy","5. Stakeholder Segmentation","6. Communication Plan","7. Training Programme","8. Support and Hypercare","9. Adoption KPIs","10. Contingency Plans","11. Governance and Timeline","12. Conclusion","Appendix and References"]: para(x)

head("1. Executive Summary")
para("A technically successful ECP implementation also depends on users understanding the change and performing their tasks confidently. This plan combines stakeholder engagement, communications, role-based training, practical support, and adoption measurement across preparation, testing, readiness, go-live, and stabilisation.")
para("The approach uses ADKAR for individual change, Kotter’s change leadership principles for organisational momentum, and role-based learning for practical capability. All numerical targets are proposed planning thresholds and must be approved against the programme baseline.")

head("2. Objectives, Scope and Assumptions")
head("2.1 Objectives",2)
for x in ["Build awareness of why ECP is being introduced.","Prepare payroll and HR teams to perform responsibilities accurately and on schedule.","Help managers and employees understand relevant self-service and support processes.","Identify resistance and capability gaps early.","Provide go-live support and measure sustained adoption."]: doc.add_paragraph(x,style="List Bullet")
head("2.2 Scope",2)
para("In scope: impact assessment, stakeholder engagement, communications, training, support, hypercare, feedback, adoption KPIs and contingency planning. Technical configuration, payroll policy decisions, statutory interpretation and production payroll execution remain with authorised functional, technical, payroll and legal owners.")
head("2.3 Assumptions",2)
for x in ["The programme has an approved implementation and go-live schedule.","Local payroll calendars, languages, accessibility, privacy and employee-representation needs will be confirmed.","Training uses a representative non-production environment and approved sample data.","Payroll controls, segregation of duties and authorised approvals remain mandatory."]: doc.add_paragraph(x,style="List Bullet")

head("3. Research Foundation and Best-Practice Frameworks")
head("3.1 ADKAR model",2)
tbl(["Element","Meaning","ECP application"],[
["Awareness","Understand why","Sponsor announcement, business case, impact briefings and pulse survey."],
["Desire","Want to participate","Role-specific benefits, manager conversations and listening sessions."],
["Knowledge","Know what to do","Role-based learning, demonstrations, job aids and quizzes."],
["Ability","Perform in practice","Sandbox exercises, coaching and observed task completion."],
["Reinforcement","Sustain the change","Refresher learning, recognition, issue reviews and adoption KPIs."]])
head("3.2 Kotter’s change leadership principles",2)
tbl(["Principle","ECP application"],[
["Create urgency","Explain verified business drivers and the need for consistent processes."],
["Build a coalition","Bring sponsors, HR, payroll, IT, managers and employee representatives together."],
["Set the vision","Describe the future payroll and employee-service experience in plain language."],
["Communicate the vision","Repeat approved messages through town halls, email, intranet and managers."],
["Remove barriers","Resolve access, capacity, language, process and training issues."],
["Create short-term wins","Share pilot completion and readiness milestones."],
["Sustain momentum","Use feedback and adoption data to improve."],
["Anchor the change","Update procedures, onboarding and role expectations."]])
head("3.3 Role-based learning principles",2)
para("Train people on the tasks they must perform, not on every system feature. Use demonstrations, guided practice, realistic scenarios, accessible job aids and assessments. Provide extra practice for high-risk payroll activities.")
for x in ["User-centred, role-specific and jargon-free.","Transparent and timely communication.","Practice before production; protect payroll data.","Accessible formats, captions, language support and alternate sessions.","Measure task ability, not attendance alone.","Respect local consultation, privacy and employment requirements."]: doc.add_paragraph(x,style="List Bullet")

head("4. Change Management Strategy")
tbl(["Workstream","Activities","Owner","Output"],[
["Leadership","Approve case for change, sponsor narrative and decisions","Sponsor","Approved change story"],
["Impact assessment","Map process, role, policy and behaviour changes","Change lead + SMEs","Impact register"],
["Engagement","Interviews, workshops, champions and feedback","Change lead / HR","Stakeholder map"],
["Communications","Phased messages, manager toolkit and FAQs","Communications lead","Communication calendar"],
["Learning","Curriculum, training, practice and assessment","Training lead + SMEs","Materials and results"],
["Readiness","Access, training, support and cutover checks","Programme manager","Readiness dashboard"],
["Reinforcement","Hypercare, coaching, refresher learning and KPI review","Service owner","Adoption dashboard"]])
head("4.1 Impact assessment",2)
para("For each role and location record current task, future task, degree of change, affected policy/control, required skill, likely concern, communication, training, owner and due date. Validate with people who perform the work.")
head("4.2 Change champions",2)
para("Nominate trusted representatives from payroll, HR, business units and locations. Champions explain approved messages, test materials, collect questions and route issues. They must not perform or approve payroll transactions outside their authorised role.")

head("5. Stakeholder Segmentation")
tbl(["Group","Impact / concern","Response","Owner / channel"],[
["Payroll administrators","High: payroll cycles, exceptions, reconciliation, deadlines","Detailed workshops, sandbox practice, scenario assessment","Payroll lead / training"],
["HR partners / operations","Employee data, effective dates, approvals, hand-offs","Workflow demos, case exercises, job aids","HR process owner"],
["Managers","Approvals, team questions, responsibilities","Briefings, approval demos, talking points","HR business partner"],
["All employees","Payslip access, self-service and support","Simple guides, videos, FAQs and drop-ins","HR communications"],
["Works councils / representatives","Employee impact, transparency, privacy and consultation","Early formal consultation, impact information, issue log","HR / ER / Legal"],
["IT / service desk","Access, integrations, incidents and routing","Support training, runbooks and simulations","IT service owner"],
["Executives","Continuity, readiness, adoption and risk","Decision briefs and dashboards","Programme manager"]])
para("Where consultation or approval is required, follow applicable local law, collective agreements and internal policy. Consultation is an ongoing process, not a one-time notification.")

head("6. Communication Plan")
head("6.1 Key messages",2)
for x in ["Why: explain the verified business reason for the ECP change.","What changes: state only confirmed process, screen, responsibility and date changes.","What stays the same: confirm policies and pay dates with the relevant owner before communicating.","What users do: complete assigned learning, verify access and use approved support channels.","Where to get help: publish one authoritative FAQ portal and escalation route.","Privacy: explain approved handling of employee information and direct questions to the privacy contact."]: doc.add_paragraph(x,style="List Bullet")
head("6.2 Communication calendar",2)
tbl(["Phase","Audience / message","Channel","Owner"],[
["T-16 to T-12","All staff and leaders: sponsor announcement and reason for change","Email, intranet, town hall","Sponsor + Communications"],
["T-12 to T-8","Payroll, HR, managers, representatives: impact workshops and consultation","Workshops, formal meetings","Change lead + HR/ER"],
["T-8 to T-4","Champions and SMEs: process previews, pilot updates and draft FAQs","Teams, intranet","Process owners"],
["T-4 to T-1","All users: training invites, access steps and readiness checklist","Email, LMS, manager cascade","Training + Communications"],
["Go-live","All users: launch notice, support hours and known issues","Email, intranet banner","Sponsor + IT"],
["T+1 to T+4","All users: service updates, tips and resolved FAQs","Portal, team huddles","Service owner"],
["T+1 to T+3 months","All users: adoption results and improvements","Intranet, review meetings","Change lead"]])
head("6.3 Communication flow",2)
tbl(["Direction","Flow"],[
["Downward","Executive sponsor / steering committee → Change & communications lead → HR/payroll leads, champions and managers → Employees / end users"],
["Upward","Employees / end users → managers, champions and portal feedback → Change lead → issue owner / steering decision → approved response and updated FAQ"]])
para("Communication must be two-way. Confidential employee-relations concerns use the designated confidential channel.")

head("7. Training Programme")
head("7.1 Role-based curriculum",2)
tbl(["Audience","Topics","Format / duration","Assessment"],[
["Payroll administrators – core","Payroll calendar, data checks, payroll run stages, exceptions, reconciliation, approvals","2 × 3-hour instructor-led sandbox labs","Practical scenario and critical-step checklist"],
["Payroll administrators – advanced","Off-cycle cases, corrections, retroactivity, error triage and controls","3-hour coached workshop","Case resolution exercise"],
["HR partners","Employee data, effective dating, organisational changes and workflows","2-hour demo + practice","Quiz and data-change exercise"],
["Managers","Approvals, manager tasks, team support and escalation","60–75-minute demo","Approval simulation / quiz"],
["All employees","Accessing payslips/services, credentials and support","20–30-minute self-paced module","Short knowledge check"],
["Service desk / IT","Access, incident categories, triage, privacy and escalation","2–3-hour workshop","Ticket simulation"],
["Change champions","Change story, listening, FAQs and feedback capture","90-minute briefing","Role-play"]])
head("7.2 Training schedule",2)
tbl(["Timing","Activity","Target"],[
["T-8 to T-6","Confirm role mapping, curriculum, trainers, environment and materials","100% roles mapped"],
["T-6 to T-4","Pilot sessions and revise materials","Pilot actions reviewed"],
["T-4 to T-2","Payroll and HR training; make-up sessions","≥90% assigned users trained"],
["T-2 to T-1","Manager, employee, service desk and champion sessions","≥95% critical payroll users pass"],
["T-1","Remediation, access checks and readiness review","No unmitigated critical gap"],
["T0 to T+2","Floor-walking, drop-ins and refreshers","Coverage for key payroll windows"],
["T+3 to T+8","Refresher learning and advanced coaching","Gaps reduced and recorded"]])
head("7.3 Delivery logistics",2)
for x in ["Training owner: Training Lead with payroll and HR subject-matter experts.","Class size: 8–12 for hands-on payroll labs; use smaller practice groups for larger cohorts.","Environment: stable training tenant, role-based accounts and approved sample data.","Schedule around payroll close, statutory deadlines, shift peaks and local time zones.","Materials: facilitator guide, workbook, job aids, short recordings where permitted, FAQ and assessment rubric.","Accessibility: captions, readable formats, language support and alternative sessions.","Record attendance, completion and assessment securely with minimum necessary personal data."]: doc.add_paragraph(x,style="List Bullet")
head("7.4 Evaluation",2)
tbl(["Level","Method","Success signal"],[
["Reaction","Post-session survey","Average ≥4/5"],
["Learning","Quiz and practical assessment","≥80% quiz; ≥95% pass for critical payroll roles"],
["Behaviour","Manager observation and ticket review","Fewer repeat errors and less assistance"],
["Results","Payroll accuracy, timeliness, self-service and ticket trends","Compare monthly with approved baseline"]])
para("Learners below the required standard receive coaching and reassessment. Critical payroll tasks must not be performed independently until competency and access requirements are met.")

head("8. Support and Hypercare")
tbl(["Tier","Responsibility / examples","Proposed target"],[
["Tier 0 – Self-service","FAQ portal, videos, known issues; e.g. payslip access guidance","Available continuously where platform permits; review weekly"],
["Tier 1 – Service desk","Identity verification, categorisation, standard access/navigation issues","Acknowledge within 1 business hour during published hours"],
["Tier 2 – HR / Payroll / application","Workflow, data, configuration and payroll-specific issues","Immediate escalation for high impact; update within 4 business hours"],
["Tier 3 – Technical / vendor","Complex defects, integrations, security and product issues","Major incident process and agreed update intervals"]])
para("These are proposed targets, not vendor guarantees. Confirm service hours, severity definitions, organisational policy and vendor agreements.")
head("8.1 Hypercare rhythm",2)
for x in ["Name a hypercare lead and hold daily triage during initial stabilisation.","Maintain one issue register: severity, category, owner, due date, status, workaround and impact.","Publish support hours, channels, priorities and escalation contacts before go-live.","Provide floor-walkers or virtual clinics during payroll and employee-service peaks.","Review ticket volume, ageing and repeat incidents daily for two weeks, then weekly.","Convert recurring questions into approved FAQs and communicate fixes."]: doc.add_paragraph(x,style="List Bullet")
head("8.2 Feedback mechanisms",2)
para("Use portal forms, post-training surveys, champion feedback, manager check-ins, pulse surveys and confidential employee-relations routes. Acknowledge feedback, assign an owner and response date, and report themes without exposing personal or payroll data.")

head("9. Adoption Measurement and KPIs")
para("The change lead owns the dashboard, using data from the learning platform, service desk, payroll, HR and system reporting. Establish a baseline and approve targets with the steering committee.")
tbl(["KPI","Definition","Proposed target","Review / owner"],[
["Training completion","Completed ÷ assigned","≥95% overall; 100% critical payroll roles before independent work","Weekly / Training Lead"],
["Assessment pass","Passed ÷ assessed","≥90% overall; ≥95% critical payroll roles","Per cohort / Training"],
["User confidence","Average confidence score (1–5)","≥4.0/5","After training and T+4 / Change Lead"],
["Communication reach","Intended audience reached","≥95%","Per campaign / Communications"],
["Self-service adoption","Eligible tasks completed through enabled self-service","≥80% by T+8 where applicable","Monthly / HR owner"],
["Payroll accuracy","Corrections due to user/process error","No deterioration from agreed baseline","Each cycle / Payroll"],
["On-time payroll","Payrolls completed by approved deadline","100%","Each cycle / Payroll"],
["Support demand","Tickets per 100 users and repeat contacts","Declining trend after hypercare","Weekly / Service owner"],
["SLA resolution","Tickets resolved within agreed SLA ÷ due tickets","≥90%","Weekly / Service desk"],
["User satisfaction","Post-resolution / post-go-live score","≥4.0/5","Monthly / Service owner"]])
para("A temporary increase in tickets after launch may indicate healthy reporting rather than failure. Interpret ticket metrics alongside sentiment, task completion and payroll risk.")

head("10. Contingency and Resistance Management")
tbl(["Risk / trigger","Prevention","Contingency response","Owner"],[
["Resistance / negative sentiment","Early involvement, honest impact explanation, champions and listening sessions","Interview affected users, address valid concerns, sponsor follow-up, update risk and messages","Change Lead + Sponsor"],
["Low training attendance","Multiple sessions, manager reminders, protected time and dashboard","Make-up sessions, virtual clinics, manager escalation; no unsupervised critical tasks until competent","Training Lead + Managers"],
["Helpdesk surge","Test knowledge base, train Tier 1, publish known issues, plan peak staffing","Surge roster, prioritise payroll-critical cases, floor-walkers, approved extended hours and daily updates","Service Owner"],
["Works council objection","Early consultation, impact/privacy pack, documented questions, HR/ER/Legal involvement","Pause affected activity where required, consult formally, revise proposal/timeline and proceed only after obligations are met","HR / ER / Legal"],
["Key-user turnover","Deputies, runbooks, cross-training and central materials","Activate deputy, rapid knowledge transfer, replacement champion and accelerated onboarding","Functional Lead"],
["Training environment failure","Test tenant and accounts early; prepare offline exercises","Reschedule hands-on sessions and provide extra sandbox practice before independent work","IT + Training"],
["Payroll-critical defect","End-to-end testing, rehearsal, controls and continuity plan","Major incident process, approved payroll continuity procedure, sponsor notification and verified updates","Payroll + IT"],
["Digital access / language barrier","Assess devices, accessibility, language and location needs","Assisted access, translated/alternative materials and local sessions","HR + Change Lead"]])
head("10.1 Resistance response steps",2)
for x in ["Listen and identify whether the concern is an information gap or a genuine process/policy issue.","Record the concern, affected group, impact, urgency and evidence.","Assign an owner and response date.","Respond with facts; escalate policy, legal, privacy and payroll-control matters to authorised owners.","Confirm resolution and update the risk and communication logs."]: doc.add_paragraph(x,style="List Number")

head("11. Governance, Timeline and Responsibilities")
head("11.1 Integrated timeline",2)
tbl(["Work package","T-16 to -12","T-12 to -8","T-8 to -4","T-4 to -1","Go-live to +4","+1 to +3 months"],[
["Sponsor alignment","●","●","","","",""],
["Impact assessment","●","●","●","","",""],
["Works council consultation","●","●","●","●","",""],
["Communications","●","●","●","●","●","●"],
["Training design / pilot","","●","●","","",""],
["Training delivery","","","●","●","",""],
["Readiness checks","","","","●","●",""],
["Hypercare","","","","","●",""],
["Adoption measurement","","","Baseline","Baseline","●","●"]])
para("T = planned go-live. Align dates with the approved project plan, payroll calendar, consultation requirements and training capacity.")
head("11.2 RACI summary",2)
tbl(["Activity","Sponsor","Change Lead","HR/Payroll SMEs","Training Lead","IT/Service","Legal/ER"],[
["Approve change vision","A","R","C","I","I","C"],
["Impact assessment","I","A/R","R","C","C","C"],
["Consultation","I","C","C","I","I","A/R"],
["Communication calendar","A","R","C","C","I","C"],
["Training delivery","I","C","R","A/R","C","I"],
["Readiness recommendation","A","R","R","R","R","C"],
["Hypercare","I","C","R","C","A/R","I"],
["KPI reporting","I","A/R","R","R","R","I"]])
para("R = Responsible; A = Accountable; C = Consulted; I = Informed. Confirm accountability in formal programme governance.")
head("11.3 Governance meetings",2)
tbl(["Meeting","Frequency","Purpose"],[
["Steering review","Monthly; fortnightly near go-live","Decisions, readiness, risks and KPI trends"],
["Change champions","Fortnightly; weekly near go-live","Feedback, local impacts and message alignment"],
["Training readiness","Weekly from T-8","Attendance, materials, environment and assessment gaps"],
["Hypercare triage","Daily initially","Prioritise incidents, assign owners and communicate fixes"]])

head("12. Conclusion")
para("ECP adoption requires more than system access. Users need to understand the reason for change, practise role-specific tasks, receive timely support and see feedback lead to action. ADKAR, Kotter, role-based training, structured communication and operational KPIs provide a practical framework for a controlled transition and sustained use.")
head("Appendix A – Sample Employee Announcement")
para("We are preparing to introduce SAP SuccessFactors Employee Central Payroll as part of our work to improve and standardise payroll-related processes. Before launch, you will receive information about actions relevant to your role, training or guidance, and where to get help. Please use the official employee portal for current information and do not share passwords or payroll details through unapproved channels. Confirmed dates and employee task changes will be communicated by HR.")
head("Appendix B – Go-live Readiness Checklist")
for x in ["Stakeholder groups and role impacts validated.","Required consultation and approvals completed or tracked.","Sponsor messages, FAQs and support contacts approved.","Critical payroll and HR users trained and assessed.","Managers briefed and escalation guidance issued.","Employee instructions and accessibility alternatives available.","Service desk routing, staffing and escalation tested.","Training and production access verified by authorised owners.","Hypercare roster, issue register and triage cadence confirmed.","Payroll continuity and major-incident procedures approved."]: para("☐ "+x)
head("References and Further Reading")
for x in ["Prosci – The ADKAR Model: https://www.prosci.com/methodology/adkar","Kotter – The 8 Steps for Leading Change: https://www.kotterinc.com/methodology/8-steps/","Hiatt, J. (2006). ADKAR: A Model for Change in Business, Government and our Community.","ISO 10018:2020 – Quality management: Guidance for people engagement.","Project Management Institute – Change Management: A Practice Guide.","SAP Help Portal – SAP SuccessFactors Employee Central Payroll documentation: https://help.sap.com/docs/"]:
    doc.add_paragraph(x,style="List Number")
para("Note: This is a planning template, not legal, payroll, tax or vendor-specific implementation advice. Validate local statutory, works council, privacy, security and payroll requirements with authorised specialists.")
doc.save(OUTPUT)
print(f"Created successfully: {OUTPUT}")
