# -*- coding: utf-8 -*-
"""
Shared content model for the Global HR Executive Role & Responsibilities Playbook.
Consumed by build_docx.py and build_pptx.py.

The model is intentionally nested (Parts -> Domains -> Sub-domains -> Items)
so the generated documents are easy to navigate and act as a base playbook.
"""

META = {
    "title": "Global HR Executive",
    "subtitle": "Role & Responsibilities Playbook",
    "tagline": "An End-to-End Operating Guide \u2014 To Be Followed in Letter and Spirit",
    "version": "1.0",
    "status": "Baseline / Master Document",
    "owner": "Chief Human Resources Officer (CHRO) Office",
    "audience": "Global HR Executive and People Function Leadership",
    "date": "June 2026",
    "classification": "Internal \u2013 People Function",
}

# ---------------------------------------------------------------------------
# PART A — ROLE FOUNDATION
# ---------------------------------------------------------------------------

ROLE_MISSION = (
    "To architect and steward a globally consistent, locally relevant people "
    "strategy that attracts, develops, engages and retains world-class talent; "
    "embeds a high-performance, values-driven culture across all geographies; "
    "and positions Human Resources as a strategic business partner that "
    "demonstrably advances the organization\u2019s mission, growth and resilience."
)

PURPOSE_MANDATE = {
    "Why this role exists": [
        "Translate enterprise strategy into a coherent global people strategy and operating plan.",
        "Provide a single, accountable point of leadership for the end-to-end employee lifecycle worldwide.",
        "Balance global standardization (efficiency, equity, governance) with local responsiveness (law, culture, market).",
        "Protect the organization against people, compliance and reputational risk across jurisdictions.",
        "Build organizational capability and leadership bench strength ahead of business need.",
    ],
    "Mandate & authority": [
        "Own the global HR strategy, policy framework, operating model and people budget envelope.",
        "Set global standards, frameworks and minimum controls; approve regional/local deviations.",
        "Sign-off on org design changes, senior hiring, total-rewards philosophy and HR technology roadmap.",
        "Escalation authority for cross-border employee-relations, ethics and people-risk matters.",
        "Custodian of culture, values and the Employee Value Proposition (EVP).",
    ],
    "Boundaries (what the role does NOT do)": [
        "Does not replace local statutory/legal counsel \u2014 partners with Legal and external counsel.",
        "Does not run day-to-day line management of employees \u2014 enables managers to lead their teams.",
        "Does not own financial accounting of payroll \u2014 partners with Finance on controls and funding.",
        "Does not make unilateral decisions that breach local law or works-council agreements.",
    ],
}

ROLE_POSITIONING = {
    "Reporting & placement": [
        "Reports to: CHRO / Chief People Officer (or CEO in leaner structures).",
        "Solid-line: Regional HR Heads, Centres of Expertise (CoE) leads, HR Operations lead.",
        "Dotted-line: Regional/Country HR Business Partners aligned to business units.",
        "Peer interfaces: CFO, COO, General Counsel, CIO/CISO, business unit leaders.",
    ],
    "Span & scale": [
        "Geographic remit: all regions / countries in which the organization operates or hires.",
        "Workforce coverage: employees, contingent workers, contractors and global mobility population.",
        "Functional span: the full HR value chain (see Part B core domains).",
        "Budget: global people budget, HR function opex, total-rewards spend and technology investment.",
    ],
    "Key stakeholders": [
        "Internal: Executive Committee, Board / Remuneration & People Committee, business leaders, managers, employees, employee representative bodies / works councils, Finance, Legal, IT, Risk & Compliance.",
        "External: regulators and labor authorities, benefits & insurance providers, search firms, HR technology vendors, advisory & audit firms, industry bodies, talent communities.",
    ],
}

# ---------------------------------------------------------------------------
# PART B — CORE FUNCTIONAL DOMAINS (the nested heart of the playbook)
# Each domain: objective, sub-domains (with responsibilities), global vs local,
# key deliverables, KPIs, cadence, primary stakeholders, tools.
# ---------------------------------------------------------------------------

DOMAINS = [
    {
        "id": "B1",
        "title": "Strategic Workforce Planning & Organization Design",
        "objective": "Ensure the organization has the right number of people, with the right skills, in the right roles, locations and cost, ahead of business need.",
        "subdomains": [
            {
                "name": "Strategic Workforce Planning (SWP)",
                "items": [
                    "Build 1\u20133 year and long-range workforce plans aligned to the business strategy and financial plan.",
                    "Model demand vs. supply scenarios (build / buy / borrow / bot) by capability and geography.",
                    "Identify critical and scarce-skill roles; create pipeline and contingency plans.",
                    "Quantify workforce cost, productivity and span-of-control targets with Finance.",
                ],
            },
            {
                "name": "Organization Design & Operating Model",
                "items": [
                    "Design fit-for-purpose structures (delayering, spans & layers, shared services, CoEs).",
                    "Govern reorganizations, mergers, integrations, restructuring and reductions-in-force.",
                    "Maintain role architecture, job families, leveling and global grading.",
                    "Manage change impact, consultation obligations and transition planning.",
                ],
            },
            {
                "name": "Position & Headcount Governance",
                "items": [
                    "Operate headcount control, position management and establishment governance.",
                    "Approve new/replacement roles against the plan and budget.",
                    "Track vacancy, attrition replacement and contingent-to-permanent conversion.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Job architecture & leveling", "SWP methodology", "Org-design principles & governance"],
            "Local (adapt)": ["Statutory consultation", "Works-council engagement", "Local market role nuances"],
        },
        "deliverables": ["Global workforce plan", "Org design blueprint & change plans", "Role architecture & leveling framework", "Headcount governance dashboard"],
        "kpis": ["Plan vs. actual headcount variance", "Critical-role vacancy rate", "Workforce cost as % of revenue", "Span of control & layers", "Skills-coverage index"],
        "cadence": "SWP refresh quarterly; org-design reviews on demand; headcount governance monthly.",
        "stakeholders": ["CEO/ExCo", "Finance", "Business unit leaders", "HRBPs"],
        "tools": ["HRIS / workforce planning module", "Org-charting tooling", "Finance/FP&A models"],
    },
    {
        "id": "B2",
        "title": "Talent Acquisition, Employer Brand & Global Mobility",
        "objective": "Attract, assess and onboard high-quality talent efficiently and equitably across all markets, and move talent across borders compliantly.",
        "subdomains": [
            {
                "name": "Global Talent Acquisition",
                "items": [
                    "Own the global hiring strategy, sourcing channels and recruitment operating model.",
                    "Standardize structured, bias-aware selection and assessment methods.",
                    "Govern recruitment vendors, RPO, agencies and search-firm panels.",
                    "Ensure positive, inclusive and consistent candidate experience worldwide.",
                ],
            },
            {
                "name": "Employer Branding & EVP",
                "items": [
                    "Define and activate the Employee Value Proposition and employer brand.",
                    "Manage employer reputation across review platforms and talent communities.",
                    "Build talent pipelines, university and early-careers programs.",
                ],
            },
            {
                "name": "Onboarding & Pre-boarding",
                "items": [
                    "Design a consistent global onboarding journey with local compliance steps.",
                    "Ensure time-to-productivity and first-90-days experience are measured.",
                ],
            },
            {
                "name": "Global Mobility & Immigration",
                "items": [
                    "Govern international assignments, relocations, and cross-border remote work.",
                    "Manage immigration, visas, posted-worker and permanent-establishment risk with Legal/Tax.",
                    "Administer mobility policy tiers, cost estimates and assignment letters.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["EVP & employer brand", "Selection methodology", "Mobility policy framework", "ATS & data standards"],
            "Local (adapt)": ["Sourcing channels", "Immigration & right-to-work", "Local interview norms & languages"],
        },
        "deliverables": ["Global hiring plan & funnel", "EVP & employer-brand playbook", "Onboarding journey map", "Global mobility policy suite"],
        "kpis": ["Time-to-fill / time-to-hire", "Quality of hire & 1-year retention", "Offer-acceptance rate", "Cost per hire", "Candidate NPS", "Diversity of slates & hires", "Onboarding satisfaction"],
        "cadence": "Funnel review weekly; pipeline & brand review monthly; mobility caseload monthly.",
        "stakeholders": ["Hiring managers", "Legal/Immigration", "Tax", "Marketing/Comms"],
        "tools": ["ATS", "CRM/sourcing", "Assessment platforms", "Mobility/immigration vendors"],
    },
    {
        "id": "B3",
        "title": "Total Rewards \u2014 Compensation, Benefits & Recognition",
        "objective": "Design and govern competitive, equitable, compliant and cost-effective reward programs that drive the right behaviors and outcomes globally.",
        "subdomains": [
            {
                "name": "Compensation Strategy & Architecture",
                "items": [
                    "Own the global pay philosophy, market positioning and pay-mix principles.",
                    "Maintain salary structures, ranges, grades and geographic differentials.",
                    "Run the annual compensation review, merit, promotion and budget cycle.",
                    "Govern executive compensation in partnership with the Remuneration Committee.",
                ],
            },
            {
                "name": "Variable Pay & Incentives",
                "items": [
                    "Design short-term incentive (bonus) and sales-incentive plans linked to performance.",
                    "Administer long-term incentives / equity and deferral programs.",
                ],
            },
            {
                "name": "Benefits & Wellbeing Programs",
                "items": [
                    "Govern health, retirement, insurance and leave programs by country.",
                    "Optimize benefit cost, broker relationships and renewal negotiations.",
                    "Ensure statutory minimums and harmonize discretionary benefits where feasible.",
                ],
            },
            {
                "name": "Pay Equity & Transparency",
                "items": [
                    "Run pay-equity analyses and remediation; meet pay-transparency obligations.",
                    "Maintain audit-ready documentation and governance evidence.",
                ],
            },
            {
                "name": "Recognition",
                "items": [
                    "Operate global recognition frameworks that reinforce values and performance.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Pay philosophy", "Grading & ranges methodology", "Incentive plan design", "Equity programs"],
            "Local (adapt)": ["Statutory benefits", "Market benchmarks", "Allowances & tax-efficient elements"],
        },
        "deliverables": ["Global rewards philosophy", "Salary structures & ranges", "Incentive plan rules", "Benefits catalogue", "Pay-equity report"],
        "kpis": ["Compa-ratio & range penetration", "Pay-equity gap (adjusted)", "Total-rewards cost vs. budget", "Benefit utilization & cost trend", "Offer competitiveness", "Reward-related attrition"],
        "cadence": "Annual comp cycle; benefits renewals annually; benchmarking annually; equity reviews semi-annual.",
        "stakeholders": ["Remuneration Committee", "Finance", "Payroll", "Brokers/Actuaries"],
        "tools": ["Comp planning tool", "Benchmark surveys", "Benefits admin platforms"],
    },
    {
        "id": "B4",
        "title": "Talent Management, Performance & Succession",
        "objective": "Maximize individual and organizational performance and ensure a robust leadership pipeline for current and future needs.",
        "subdomains": [
            {
                "name": "Performance Management",
                "items": [
                    "Own the performance philosophy, goal-setting (OKR/SMART) and review cadence.",
                    "Drive continuous feedback, calibration and differentiation of outcomes.",
                    "Link performance to reward, development and consequence management.",
                ],
            },
            {
                "name": "Talent Review & Succession",
                "items": [
                    "Run talent reviews, 9-box calibration and succession planning for critical roles.",
                    "Identify, accelerate and retain high-potential and successor populations.",
                    "Maintain succession depth and readiness for executive and pivotal roles.",
                ],
            },
            {
                "name": "Career Frameworks & Internal Mobility",
                "items": [
                    "Maintain career paths, internal marketplace and promotion governance.",
                    "Promote internal fill of roles and cross-functional movement.",
                ],
            },
            {
                "name": "Assessment & Development Planning",
                "items": [
                    "Deploy leadership assessment, 360-feedback and individual development plans.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Performance philosophy & ratings", "Talent review framework", "Succession criteria"],
            "Local (adapt)": ["Cultural calibration norms", "Local promotion practices"],
        },
        "deliverables": ["Performance framework", "Talent & succession plans", "High-potential program", "Calibration outputs"],
        "kpis": ["Goal-setting completion", "Succession coverage & readiness", "Internal-fill rate", "High-potential retention", "Performance-distribution health"],
        "cadence": "Goals annually with quarterly check-ins; talent reviews semi-annual; succession annually.",
        "stakeholders": ["ExCo", "Business leaders", "HRBPs", "L&D"],
        "tools": ["Performance module", "Talent marketplace", "Assessment vendors"],
    },
    {
        "id": "B5",
        "title": "Learning, Development & Capability Building",
        "objective": "Build current and future workforce capability and a culture of continuous learning aligned to strategy.",
        "subdomains": [
            {
                "name": "Capability & Skills Strategy",
                "items": [
                    "Define enterprise skills taxonomy and prioritized capability gaps.",
                    "Plan reskilling/upskilling for transformation and emerging technologies (incl. AI).",
                ],
            },
            {
                "name": "Leadership & Management Development",
                "items": [
                    "Curate leadership pipelines, manager-capability and executive development.",
                    "Embed coaching and mentoring at scale.",
                ],
            },
            {
                "name": "Learning Delivery & Experience",
                "items": [
                    "Operate the learning ecosystem (LMS/LXP), curricula and certification.",
                    "Blend digital, social and in-person learning; measure effectiveness and ROI.",
                ],
            },
            {
                "name": "Compliance & Mandatory Training",
                "items": [
                    "Ensure mandatory training (ethics, safety, data, anti-harassment) completion and evidence.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Skills taxonomy", "Leadership curricula", "Learning platforms"],
            "Local (adapt)": ["Language localization", "Statutory training", "Local delivery partners"],
        },
        "deliverables": ["Capability strategy", "Leadership academy", "Learning catalogue", "Skills taxonomy"],
        "kpis": ["Learning hours & completion", "Skills-gap closure", "Manager-effectiveness index", "Mandatory-training compliance", "Learning ROI / impact"],
        "cadence": "Capability planning annually; program delivery continuous; compliance training annual.",
        "stakeholders": ["Business leaders", "Talent Management", "Compliance"],
        "tools": ["LMS/LXP", "Content providers", "Coaching platforms"],
    },
    {
        "id": "B6",
        "title": "Culture, Engagement & Employee Experience (EX)",
        "objective": "Cultivate a values-led, inclusive, high-trust culture and an employee experience that drives engagement, wellbeing and retention.",
        "subdomains": [
            {
                "name": "Culture & Values",
                "items": [
                    "Define, embed and measure organizational values and behaviors.",
                    "Steward culture through change, growth and integration.",
                ],
            },
            {
                "name": "Engagement & Listening",
                "items": [
                    "Run engagement and continuous-listening (pulse) programs and act on insight.",
                    "Close the loop with managers and leaders on action planning.",
                ],
            },
            {
                "name": "Employee Experience & Journeys",
                "items": [
                    "Map and improve key moments-that-matter across the lifecycle.",
                    "Design EX with HR services, technology and workplace teams.",
                ],
            },
            {
                "name": "Wellbeing & Health",
                "items": [
                    "Govern physical, mental, financial and social wellbeing programs.",
                    "Coordinate Employee Assistance Programs and psychological safety.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Values framework", "Engagement survey", "EX principles"],
            "Local (adapt)": ["Local wellbeing offerings", "Cultural events & norms"],
        },
        "deliverables": ["Culture roadmap", "Engagement survey & action plans", "EX journey maps", "Wellbeing framework"],
        "kpis": ["Engagement / eNPS", "Participation rate", "Action-plan completion", "Regretted attrition", "Wellbeing utilization"],
        "cadence": "Annual survey + quarterly pulses; culture initiatives continuous.",
        "stakeholders": ["All leaders", "Comms", "Facilities/Workplace"],
        "tools": ["Engagement platform", "EX/journey tools", "EAP providers"],
    },
    {
        "id": "B7",
        "title": "Diversity, Equity, Inclusion & Belonging (DEIB)",
        "objective": "Build a diverse workforce and an equitable, inclusive environment where everyone can belong and contribute their best.",
        "subdomains": [
            {
                "name": "DEIB Strategy & Goals",
                "items": [
                    "Set representation, equity and inclusion goals aligned to law and ambition.",
                    "Integrate DEIB into talent, reward and leadership processes.",
                ],
            },
            {
                "name": "Inclusive Practices & ERGs",
                "items": [
                    "Embed inclusive hiring, development and promotion practices.",
                    "Enable Employee Resource Groups and allyship.",
                ],
            },
            {
                "name": "Measurement & Reporting",
                "items": [
                    "Track representation and inclusion metrics; meet disclosure obligations.",
                    "Govern data privacy and self-ID across jurisdictions.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["DEIB strategy & principles", "Inclusion index"],
            "Local (adapt)": ["Permissible diversity data", "Local priorities & law"],
        },
        "deliverables": ["DEIB strategy & scorecard", "Inclusive-hiring standards", "ERG framework"],
        "kpis": ["Representation at levels", "Inclusion-index score", "Equity gaps closure", "Diverse-slate adherence"],
        "cadence": "Strategy annual; scorecard quarterly; reviews ongoing.",
        "stakeholders": ["ExCo", "DEIB council", "Legal", "Comms"],
        "tools": ["Analytics/dashboards", "Survey tools"],
    },
    {
        "id": "B8",
        "title": "Employee Relations, Labor Relations & Industrial Relations",
        "objective": "Maintain fair, lawful and constructive relationships with employees and their representatives, minimizing people risk and disruption.",
        "subdomains": [
            {
                "name": "Employee Relations (ER) Casework",
                "items": [
                    "Govern grievance, disciplinary, investigation and conduct processes.",
                    "Ensure consistency, fairness and documentation across regions.",
                ],
            },
            {
                "name": "Labor & Union Relations",
                "items": [
                    "Manage collective bargaining, works councils and consultation obligations.",
                    "Maintain constructive social dialogue and dispute resolution.",
                ],
            },
            {
                "name": "Policy & Conduct",
                "items": [
                    "Own the global policy framework, code of conduct and acceptable-behavior standards.",
                    "Operate whistleblowing/speak-up intake and case governance.",
                ],
            },
            {
                "name": "Restructuring & Exits",
                "items": [
                    "Govern lawful, humane separations, redundancies and settlement processes.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Policy framework", "Investigation standards", "Speak-up channel"],
            "Local (adapt)": ["Statutory ER process", "CBA terms", "Notice & severance rules"],
        },
        "deliverables": ["Global policy library", "ER case-management standards", "Collective-agreement register"],
        "kpis": ["Case volume, cycle time & outcomes", "Grievance/dispute rate", "Tribunal/litigation exposure", "Policy coverage & acknowledgment"],
        "cadence": "Casework continuous; labor negotiations per cycle; policy review annual.",
        "stakeholders": ["Legal", "Managers", "Employee representatives", "Compliance"],
        "tools": ["Case-management system", "Speak-up hotline", "Policy portal"],
    },
    {
        "id": "B9",
        "title": "HR Operations, Shared Services & Payroll Governance",
        "objective": "Deliver accurate, efficient, compliant and great-experience HR services across the employee lifecycle at global scale.",
        "subdomains": [
            {
                "name": "HR Service Delivery Model",
                "items": [
                    "Operate the tiered service model (self-service, shared services, CoE, HRBP).",
                    "Define SLAs, knowledge base and case management with continuous improvement.",
                ],
            },
            {
                "name": "Lifecycle Administration",
                "items": [
                    "Govern hire-to-retire transactions, contracts, documentation and records.",
                    "Ensure data accuracy and timeliness across systems.",
                ],
            },
            {
                "name": "Payroll Governance (interface)",
                "items": [
                    "Govern payroll inputs, controls and SOX-style segregation with Finance/payroll vendors.",
                    "Ensure on-time, accurate, compliant pay in every country.",
                ],
            },
            {
                "name": "Process Excellence & Automation",
                "items": [
                    "Standardize, simplify and automate processes; deploy AI/RPA where valuable.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Service model & SLAs", "Core processes", "Data standards"],
            "Local (adapt)": ["Statutory documents", "Payroll providers", "Local filings"],
        },
        "deliverables": ["HR service catalogue & SLAs", "Process playbooks", "Payroll control framework"],
        "kpis": ["SLA attainment", "Case resolution & CSAT", "Payroll accuracy & timeliness", "Cost per employee served", "Automation rate", "Data-quality score"],
        "cadence": "Operations daily/weekly; SLA review monthly; payroll per pay-cycle.",
        "stakeholders": ["Finance/Payroll", "IT", "Managers", "Employees"],
        "tools": ["HRIS", "Case/ticketing", "Payroll platforms", "RPA"],
    },
    {
        "id": "B10",
        "title": "People Analytics, HR Technology & Data",
        "objective": "Turn people data into trusted insight and provide a scalable, secure, intelligent HR technology ecosystem.",
        "subdomains": [
            {
                "name": "People Analytics & Insight",
                "items": [
                    "Build the HR metrics framework, dashboards and predictive analytics.",
                    "Provide decision-grade insight on attrition, hiring, cost, skills and engagement.",
                ],
            },
            {
                "name": "HR Technology Roadmap",
                "items": [
                    "Own the HR tech strategy, architecture and vendor portfolio.",
                    "Lead system selection, implementation and adoption.",
                ],
            },
            {
                "name": "Data Governance & Privacy",
                "items": [
                    "Govern people-data quality, security, retention and cross-border transfer.",
                    "Ensure privacy-by-design and lawful processing with DPO/Legal.",
                ],
            },
            {
                "name": "AI & Responsible Automation",
                "items": [
                    "Govern responsible, fair and explainable use of AI in HR decisions.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Metrics framework", "Core HRIS", "Data model & governance"],
            "Local (adapt)": ["Local data-residency", "Statutory reporting feeds"],
        },
        "deliverables": ["People-analytics dashboard suite", "HR tech roadmap", "Data-governance & privacy standards", "AI-use guardrails"],
        "kpis": ["Data-quality / completeness", "Dashboard adoption", "Insight-to-action rate", "System availability", "Privacy incidents (zero target)"],
        "cadence": "Reporting monthly; roadmap reviews quarterly; data audits periodic.",
        "stakeholders": ["IT/CISO", "DPO/Legal", "Finance", "Business leaders"],
        "tools": ["HRIS/analytics", "BI tools", "Data platform"],
    },
    {
        "id": "B11",
        "title": "HR Compliance, Risk, Ethics & Governance",
        "objective": "Ensure the people function operates lawfully, ethically and within risk appetite across every jurisdiction.",
        "subdomains": [
            {
                "name": "Employment Law & Regulatory Compliance",
                "items": [
                    "Maintain a global compliance map of employment, immigration, pay and benefits law.",
                    "Operate controls, monitoring and statutory reporting (e.g., pay gap, EEO-type filings).",
                ],
            },
            {
                "name": "People Risk Management",
                "items": [
                    "Maintain the people-risk register, controls and mitigation plans.",
                    "Manage business continuity and crisis response for the workforce.",
                ],
            },
            {
                "name": "Ethics, Conduct & Confidentiality",
                "items": [
                    "Champion ethics, conflicts-of-interest and confidentiality across HR.",
                    "Govern investigations independence and remediation.",
                ],
            },
            {
                "name": "Audit & Assurance",
                "items": [
                    "Manage internal/external HR audits and remediation tracking.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["Risk framework", "Minimum controls", "Ethics standards"],
            "Local (adapt)": ["Country law specifics", "Local filings", "Regulator engagement"],
        },
        "deliverables": ["Global compliance map", "People-risk register", "Controls & audit calendar", "Ethics & confidentiality standards"],
        "kpis": ["Compliance breaches (zero target)", "Audit findings & closure", "Statutory filing timeliness", "Risk-mitigation completion"],
        "cadence": "Compliance monitoring continuous; risk reviews quarterly; audits per plan.",
        "stakeholders": ["Legal", "Risk & Compliance", "Internal Audit", "DPO"],
        "tools": ["GRC/compliance tooling", "Policy portal", "Audit trackers"],
    },
    {
        "id": "B12",
        "title": "HR Strategy, Business Partnering & Stakeholder Leadership",
        "objective": "Act as a strategic partner to the business and lead the HR function to deliver measurable business impact.",
        "subdomains": [
            {
                "name": "Strategic Business Partnering",
                "items": [
                    "Translate business strategy into people priorities for each unit and region.",
                    "Advise and coach senior leaders on org, talent and culture decisions.",
                ],
            },
            {
                "name": "HR Function Leadership",
                "items": [
                    "Lead, develop and resource the global HR team and operating model (CoE/HRBP/Ops).",
                    "Set the HR function strategy, OKRs, budget and transformation agenda.",
                ],
            },
            {
                "name": "Board & Executive Engagement",
                "items": [
                    "Support the Board / People & Remuneration Committee with insight and governance.",
                    "Represent the people agenda in executive decision-making.",
                ],
            },
            {
                "name": "Communications & Change Leadership",
                "items": [
                    "Lead people-related communications and large-scale change adoption.",
                ],
            },
            {
                "name": "Sustainability / ESG \u2013 Social",
                "items": [
                    "Own the workforce-related ESG/social agenda and human-capital disclosures.",
                ],
            },
        ],
        "global_local": {
            "Global (standardize)": ["HR strategy & OKRs", "Partnering model", "Governance reporting"],
            "Local (adapt)": ["Regional business priorities", "Local stakeholder engagement"],
        },
        "deliverables": ["People strategy on a page", "HR function plan & budget", "Board people pack", "Human-capital disclosures"],
        "kpis": ["Business-impact / strategic-initiative delivery", "Stakeholder satisfaction", "HR cost-to-serve", "Function engagement & capability"],
        "cadence": "Strategy annual; business reviews quarterly; Board per calendar.",
        "stakeholders": ["CEO/ExCo", "Board committees", "BU leaders", "Finance"],
        "tools": ["Strategy/OKR tooling", "Reporting & dashboards"],
    },
]

# ---------------------------------------------------------------------------
# PART C — OPERATING MODEL & GOVERNANCE
# ---------------------------------------------------------------------------

OPERATING_MODEL = {
    "Global HR operating model (three-pillar / Ulrich+)": [
        "Centres of Expertise (CoE): design global frameworks (rewards, talent, L&D, DEIB, analytics).",
        "HR Business Partners (HRBP): embed strategy with business units and regions.",
        "HR Operations / Shared Services: deliver scaled, efficient transactional services.",
        "Employee/Manager self-service: digital-first access to information and actions.",
        "The Global HR Executive integrates all pillars under one coherent strategy and governance.",
    ],
    "Global vs. local principle": [
        "Standardize globally what protects equity, governance, brand and efficiency.",
        "Localize what is required by law, culture and market competitiveness.",
        "Apply the rule: 'Global framework, local flavor; comply globally, adapt locally.'",
    ],
}

# RACI matrix: rows = activities, columns headers below
RACI_COLUMNS = ["Activity / Decision", "Global HR Exec", "CHRO/Board", "Regional HR/HRBP", "Line Manager", "Finance/Legal"]
RACI_ROWS = [
    ["Global people strategy & OKRs", "A/R", "A", "C", "I", "C"],
    ["HR policy framework & standards", "A/R", "A", "C", "I", "C"],
    ["Org design & restructuring", "A", "C", "R", "C", "C"],
    ["Annual compensation & rewards cycle", "A/R", "A", "C", "C", "C"],
    ["Executive compensation", "R", "A", "I", "I", "C"],
    ["Senior / critical hiring", "A", "C", "R", "C", "I"],
    ["Talent review & succession", "A/R", "C", "R", "C", "I"],
    ["Engagement survey & action", "A", "I", "R", "R", "I"],
    ["ER investigations & discipline", "A", "I", "R", "R", "C"],
    ["Collective bargaining", "A", "C", "R", "C", "C"],
    ["HR technology investment", "A/R", "A", "C", "I", "C"],
    ["People data privacy & compliance", "A", "I", "C", "I", "R"],
]
RACI_LEGEND = "R = Responsible (does the work) | A = Accountable (owns the outcome) | C = Consulted | I = Informed"

# Governance cadence calendar
CADENCE_COLUMNS = ["Rhythm", "Forum / Activity", "Purpose", "Key Outputs"]
CADENCE_ROWS = [
    ["Daily / Weekly", "HR Ops standups; hiring funnel; ER triage", "Run-the-function execution", "Service & risk status"],
    ["Monthly", "People scorecard; headcount & cost review; SLA review", "Operational steering & control", "Dashboards, actions"],
    ["Quarterly", "Business reviews; SWP refresh; talent & DEIB scorecards; risk review", "Strategic alignment & insight", "QBR pack, plan updates"],
    ["Semi-annual", "Talent reviews & calibration; pay-equity review", "Talent & fairness assurance", "Succession & equity actions"],
    ["Annual", "People strategy; comp & benefits cycle; engagement survey; budget; audits", "Plan, reward, listen, assure", "Strategy, budget, survey"],
    ["Event-driven", "M&A/integration; restructuring; crisis; regulatory change", "Respond to change & risk", "Transition & response plans"],
]

# ---------------------------------------------------------------------------
# PART D — COMPETENCIES & SUCCESS PROFILE
# ---------------------------------------------------------------------------

COMPETENCIES = {
    "Strategic & business competencies": [
        "Business & commercial acumen \u2014 connects people decisions to value.",
        "Strategic thinking & workforce foresight.",
        "Financial literacy and budget stewardship.",
        "Data fluency and evidence-based decision-making.",
    ],
    "Leadership & interpersonal": [
        "Executive presence and influence with the Board and C-suite.",
        "Stakeholder management and trusted-advisor credibility.",
        "Change leadership and resilience.",
        "Team leadership and talent multiplier.",
    ],
    "Functional / technical HR mastery": [
        "Depth across the full HR value chain (reward, talent, ER, ops, analytics).",
        "Employment law, governance and risk literacy across jurisdictions.",
        "HR technology and digital/AI fluency.",
        "Program and project delivery at scale.",
    ],
    "Global mindset & ethics": [
        "Cultural agility and inclusion across geographies.",
        "Integrity, confidentiality and ethical courage.",
        "Geopolitical and regulatory awareness.",
        "Sustainability and social-responsibility orientation.",
    ],
}

PROFICIENCY_NOTE = (
    "Recommended proficiency: Strategic/business and leadership competencies at 'Expert/Strategic'; "
    "functional mastery at 'Advanced/Expert'; with demonstrated multi-country and matrixed experience."
)

# ---------------------------------------------------------------------------
# PART E — PERFORMANCE, ACCOUNTABILITY & ONBOARDING
# ---------------------------------------------------------------------------

SCORECARD_COLUMNS = ["Perspective", "Representative KPIs", "Illustrative Target"]
SCORECARD_ROWS = [
    ["Business impact", "Workforce cost % revenue; strategic-initiative delivery", "On plan / >90% delivered"],
    ["Talent", "Critical-role vacancy; succession coverage; quality of hire", "<5% / >2 ready successors"],
    ["Engagement & culture", "Engagement / eNPS; regretted attrition", "Top-quartile / declining"],
    ["Diversity & inclusion", "Representation at leadership; inclusion index", "Goal trajectory met"],
    ["Operational excellence", "SLA attainment; payroll accuracy; data quality", ">95% / >99.5%"],
    ["Compliance & risk", "Breaches; audit closure; filing timeliness", "Zero / 100% on time"],
]

PLAN_30_60_90 = {
    "First 30 days \u2014 Listen & Learn": [
        "Meet ExCo, Board sponsors, HR leadership and key business stakeholders.",
        "Assess the current people strategy, operating model, team and technology.",
        "Review the people scorecard, risks, compliance posture and budget.",
        "Map stakeholders and quick-win opportunities.",
    ],
    "31\u201360 days \u2014 Diagnose & Align": [
        "Validate priorities against business strategy; confirm the people agenda.",
        "Identify capability gaps in the HR function and critical risks.",
        "Draft the people strategy on a page and target operating model.",
        "Align with CHRO/CEO and key partners on direction.",
    ],
    "61\u201390 days \u2014 Plan & Mobilize": [
        "Publish the people strategy, OKRs and governance cadence.",
        "Launch priority initiatives and quick wins; set the scorecard baseline.",
        "Confirm budget, resourcing and transformation roadmap.",
        "Establish reporting to the Board / People Committee.",
    ],
}

# ---------------------------------------------------------------------------
# PART F — APPENDICES
# ---------------------------------------------------------------------------

DOS_DONTS = {
    "Do": [
        "Lead with business outcomes and evidence.",
        "Standardize globally, adapt locally, comply everywhere.",
        "Protect confidentiality, fairness and psychological safety.",
        "Build manager capability \u2014 they own the employee experience.",
        "Document decisions and maintain audit-ready governance.",
    ],
    "Don't": [
        "Don't impose one-size-fits-all across incompatible jurisdictions.",
        "Don't bypass works councils, consultation or local law.",
        "Don't make people decisions without data and Legal input on risk.",
        "Don't treat HR technology as a strategy substitute.",
        "Don't compromise ethics for expediency.",
    ],
}

GLOSSARY = [
    ("CoE", "Centre of Expertise \u2014 specialist HR design teams."),
    ("HRBP", "HR Business Partner \u2014 embedded strategic HR for a business unit."),
    ("SWP", "Strategic Workforce Planning."),
    ("EVP", "Employee Value Proposition."),
    ("DEIB", "Diversity, Equity, Inclusion & Belonging."),
    ("ER / LR", "Employee Relations / Labor Relations."),
    ("Total Rewards", "Compensation, benefits, recognition and wellbeing combined."),
    ("9-box", "Performance vs. potential talent calibration grid."),
    ("eNPS", "Employee Net Promoter Score."),
    ("RACI", "Responsible, Accountable, Consulted, Informed decision-rights model."),
    ("HRIS", "Human Resource Information System."),
    ("GRC", "Governance, Risk and Compliance."),
]

TEMPLATES = [
    "People strategy on a page",
    "Strategic workforce plan template",
    "Org-design & change impact assessment",
    "Job architecture & leveling guide",
    "Compensation review & calibration pack",
    "Talent review / 9-box & succession template",
    "Engagement action-planning template",
    "ER investigation & case-record template",
    "HR service catalogue & SLA template",
    "People-risk register & controls log",
    "Board / People Committee reporting pack",
    "30-60-90 day onboarding plan",
]

# Convenience: the full Part structure for navigation
PARTS = [
    ("Part A", "Role Foundation \u2014 Purpose, Mandate & Positioning"),
    ("Part B", "Core Functional Domains \u2014 End-to-End Responsibilities"),
    ("Part C", "Operating Model, Governance, RACI & Cadence"),
    ("Part D", "Competencies & Success Profile"),
    ("Part E", "Performance, Accountability & 30-60-90 Onboarding"),
    ("Part F", "Appendices \u2014 Do's & Don'ts, Glossary, Templates"),
]
