# -*- coding: utf-8 -*-
"""
Content model for the HEAD OF TECHNOLOGY (Chief Technology Officer)
Role & Responsibilities Playbook.

Tailored for an enterprise technology leadership role in a regulated
financial-services context (wealth management / brokerage / advisory).
No specific company is referenced. Consumed by build_docx.py / build_pptx.py
via the PLAYBOOK_MODULE environment variable.
"""

META = {
    "title": "Head of Technology",
    "cover_title": "Head of Technology",
    "subtitle": "Chief Technology Officer \u2014 Role & Responsibilities Playbook",
    "doc_title": "Head of Technology (CTO) \u2014 Role & Responsibilities Playbook",
    "tagline": "An End-to-End Operating Guide for Enterprise Technology Leadership",
    "version": "1.0",
    "status": "Baseline / Master Document",
    "owner": "Office of the CEO / Technology Leadership",
    "audience": "Head of Technology and the Technology Leadership Team",
    "date": "June 2026",
    "classification": "Internal \u2013 Technology Function",
    "company": "Technology Function",
    "filename": "Head_of_Technology_Role_Playbook",
    "keywords": "Technology, CTO, CIO, Engineering, Leadership, Playbook, Roles, Responsibilities",
    "dimension_label": "Standardize (Enterprise) vs. Empower (Teams)",
    "operating_model_title": "Technology Operating Model",
    "operating_model_kicker": "Product-aligned delivery on shared platforms, governed centrally",
    "scorecard_title": "Balanced Technology Scorecard",
    "closing_title": "Secure. Resilient. Value-Driven.",
    "closing_subtitle": "Strategy \u2022 Delivery \u2022 Reliability \u2022 Trust",
    "intro": (
        "This document is the master reference for the Head of Technology (Chief Technology "
        "Officer) role. It defines the role end-to-end \u2014 purpose, mandate, reporting "
        "structure and resources, the full remit of technology responsibilities, the operating "
        "model, management routines and governance, the success profile, and how performance is "
        "measured. It is organized in six parts and is intended to be followed in letter and "
        "spirit, while always operating within regulatory, risk and security obligations."),
    "partb_intro": (
        "The twelve domains below constitute the full remit of the role. Each domain states its "
        "objective, the detailed responsibilities (organized by sub-domain), what is standardized "
        "at enterprise level versus empowered to teams, key deliverables, the metrics that matter, "
        "the operating cadence, primary stakeholders and enabling platforms."),
}

# ---------------------------------------------------------------------------
# PART A — ROLE FOUNDATION
# ---------------------------------------------------------------------------

ROLE_MISSION = (
    "To set and execute the enterprise technology strategy that powers the firm\u2019s growth, "
    "advisor and client experience, and competitive advantage; to deliver secure, resilient, "
    "scalable and cost-effective technology across the full stack; and to lead a high-performing "
    "engineering organization that turns business strategy into dependable, compliant and "
    "innovative technology outcomes \u2014 safely, at speed, and within risk appetite."
)

PURPOSE_MANDATE = {
    "Why this role exists": [
        "Translate enterprise and business-unit strategy into a coherent technology strategy, architecture and multi-year roadmap.",
        "Provide single, accountable leadership for the end-to-end technology estate \u2014 build and run, software to infrastructure.",
        "Ensure technology is secure, resilient and compliant in a regulated financial-services environment.",
        "Maximize the value, velocity and quality of technology delivery while controlling cost and risk.",
        "Build engineering capability, platforms and culture ahead of business need.",
    ],
    "Mandate & authority": [
        "Own the technology strategy, enterprise architecture, standards, operating model and technology budget envelope.",
        "Set and enforce engineering, security, data and architecture standards and minimum controls; approve material exceptions.",
        "Approve technology investments, build-vs-buy decisions, major vendor selections and the technology roadmap.",
        "Accountable executive for production availability, cyber-resilience posture and technology risk within appetite.",
        "Escalation authority for major incidents, security events and critical delivery or third-party risks.",
    ],
    "Boundaries (what the role does NOT do)": [
        "Does not own business product P&L \u2014 partners with business and product owners on outcomes and priorities.",
        "Does not replace the second-line risk/compliance or internal audit functions \u2014 partners with them and remains first-line accountable.",
        "Does not set regulatory policy \u2014 interprets and implements obligations with Legal, Risk and Compliance.",
        "Does not unilaterally bypass change, security or risk controls, even under delivery pressure.",
    ],
}

ROLE_POSITIONING = {
    "Reporting & governance line": [
        "Reports to: CEO or COO (CIO in some structures); member of the Executive Committee.",
        "Board interface: Technology / Cyber / Risk Committee and the Audit Committee.",
        "Chairs: Technology Leadership Team, Architecture Review Board and Technology Investment Council.",
        "Accountable to governance for availability, security, resilience, delivery and spend.",
    ],
    "Direct reports & functional pillars": [
        "Head of Software Engineering / Product Delivery.",
        "Head of Infrastructure, Cloud & Platform Engineering.",
        "Chief Information Security Officer (CISO) \u2014 direct or strong partnership line.",
        "Head of Data, Analytics & AI.",
        "Head of IT Operations, Service Management & Site Reliability (SRE).",
        "Head of Enterprise Architecture; Head of Enterprise Applications & Integration.",
        "Head of Technology PMO / Portfolio; Head of Technology Risk & Controls.",
        "Head of Vendor, Sourcing & Asset Management; Head of Technology Finance / FinOps.",
    ],
    "Span, scale & resources": [
        "People: the global engineering and technology organization (employees plus managed-service and contingent partners).",
        "Budget: the technology budget \u2014 capital (capex) and operating (opex) \u2014 including run, change and innovation.",
        "Estate: the full application portfolio, cloud and data-center infrastructure, networks, data platforms and endpoints.",
        "Portfolio: the book of technology programs and products, and the third-party/vendor ecosystem.",
        "Coverage: every business unit, corporate function, and customer/advisor-facing digital channel.",
    ],
    "Key stakeholders": [
        "Internal: CEO, COO, CFO, CRO, General Counsel, business-unit and product leaders, CISO, Data Protection Officer, Internal Audit, employees and end-users.",
        "Governance: Board Technology/Risk/Audit Committees and the Executive Committee.",
        "External: regulators and examiners, key technology and cloud vendors, managed-service partners, auditors and assessors, clients/advisors, and industry/utility providers (market data, clearing, custody).",
    ],
}

# ---------------------------------------------------------------------------
# PART B — CORE FUNCTIONAL DOMAINS
# ---------------------------------------------------------------------------

DOMAINS = [
    {
        "id": "B1",
        "title": "Technology Strategy, Architecture & Innovation",
        "objective": "Define and steward a coherent technology strategy, target architecture and innovation agenda that advance business strategy and create durable advantage.",
        "subdomains": [
            {"name": "Technology Strategy & Roadmap", "items": [
                "Translate business strategy into a multi-year technology strategy, principles and roadmap.",
                "Own the build-vs-buy-vs-partner philosophy and technology investment themes.",
                "Set north-star outcomes and align the portfolio and operating model to deliver them.",
                "Communicate the strategy to the Board, ExCo and the engineering organization.",
            ]},
            {"name": "Enterprise & Solution Architecture", "items": [
                "Maintain target-state enterprise architecture, reference patterns and technology standards.",
                "Govern key design decisions via an Architecture Review Board and Architecture Decision Records.",
                "Manage technical-debt strategy, modernization and decommissioning of legacy.",
                "Ensure architecture for security, resilience, scalability and interoperability by design.",
            ]},
            {"name": "Innovation & Emerging Technology", "items": [
                "Run a disciplined innovation pipeline (discovery, experiments, proofs-of-value).",
                "Evaluate and responsibly adopt emerging technology, including AI/GenAI, with guardrails.",
                "Maintain technology radar and partnerships with vendors, startups and academia.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Architecture principles & standards", "Technology radar & approved stack", "Investment themes & roadmap governance"],
            "Empower (Teams)": ["Solution design within guardrails", "Local experimentation & POCs", "Pattern selection from the approved set"],
        },
        "deliverables": ["Technology strategy on a page", "Target-state architecture & roadmap", "Architecture standards & ADR repository", "Technology radar", "Innovation pipeline"],
        "kpis": ["Roadmap delivery vs. plan", "Architecture-standard adherence", "Technical-debt ratio & trend", "% spend on run/change/innovate", "Value realized from innovation bets"],
        "cadence": "Strategy refresh annually; Architecture Review Board bi-weekly; technology radar quarterly.",
        "stakeholders": ["CEO/ExCo", "Business & product leaders", "Enterprise Architects", "Finance"],
        "tools": ["EA / architecture tooling", "Roadmap & portfolio tools", "ADR / docs platform"],
    },
    {
        "id": "B2",
        "title": "Software Engineering & Product Delivery",
        "objective": "Deliver high-quality software and digital products predictably, at speed and at scale, using modern engineering and product practices.",
        "subdomains": [
            {"name": "Engineering Excellence & SDLC", "items": [
                "Own engineering standards, secure SDLC, code quality, testing and definition-of-done.",
                "Drive CI/CD, trunk-based development, automation and developer experience (DevEx).",
                "Embed quality engineering, test automation and shift-left security.",
            ]},
            {"name": "Agile Delivery & Product Operating Model", "items": [
                "Run a product-aligned delivery model with empowered, outcome-focused teams.",
                "Govern intake, prioritization and dependency management across teams.",
                "Balance feature delivery with reliability, security and technical-debt work.",
            ]},
            {"name": "Release & Change Management", "items": [
                "Own safe, frequent releases with progressive delivery and automated rollback.",
                "Operate change governance integrated with risk and operations.",
            ]},
            {"name": "Developer Platforms & Productivity", "items": [
                "Provide golden paths, internal developer platforms and reusable components.",
                "Measure and improve engineering throughput, quality and flow.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Secure SDLC & quality gates", "CI/CD toolchain & golden paths", "Release & change standards"],
            "Empower (Teams)": ["Backlog & sprint ownership", "Tech choices within guardrails", "Team-level delivery metrics"],
        },
        "deliverables": ["Engineering standards & DoD", "CI/CD & DevEx platform", "Release/change framework", "Engineering metrics (DORA)"],
        "kpis": ["Deployment frequency & lead time", "Change-failure rate & MTTR", "Escaped-defect rate", "Test-automation & coverage", "Predictability (say/do)", "Developer satisfaction"],
        "cadence": "Sprint cadence (1\u20132 weeks); delivery reviews monthly; engineering-metrics review monthly.",
        "stakeholders": ["Product owners", "Engineering leads", "QA", "Operations & Security"],
        "tools": ["Git / CI/CD", "Issue tracker / ALM", "Test & code-quality tooling", "IDP / platform"],
    },
    {
        "id": "B3",
        "title": "Infrastructure, Cloud & Platform Engineering",
        "objective": "Provide secure, resilient, scalable and cost-efficient compute, network, storage and platform services across cloud and data centers.",
        "subdomains": [
            {"name": "Cloud Strategy & Operating Model", "items": [
                "Own multi/hybrid-cloud strategy, landing zones and the cloud operating model.",
                "Govern well-architected standards for security, resilience and cost.",
                "Drive cloud migration, modernization and exit/portability planning.",
            ]},
            {"name": "Platform Engineering & IaC", "items": [
                "Provide self-service platforms, infrastructure-as-code and golden modules.",
                "Standardize containers/Kubernetes, networking and shared runtime services.",
                "Automate provisioning, configuration and guardrails (policy-as-code).",
            ]},
            {"name": "Network, Compute & Data-Center", "items": [
                "Manage network, connectivity, compute, storage and remaining data-center footprint.",
                "Ensure capacity, performance and lifecycle/refresh management.",
            ]},
            {"name": "Reliability & Cost (FinOps) by Design", "items": [
                "Engineer for availability, scalability and observability from the start.",
                "Embed FinOps practices to optimize cloud unit economics.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Landing zones & guardrails", "IaC modules & platform services", "Network & security baselines"],
            "Empower (Teams)": ["Self-service provisioning", "App-level scaling choices", "Workload optimization"],
        },
        "deliverables": ["Cloud strategy & landing zones", "Platform & IaC catalog", "Network/architecture standards", "Capacity & FinOps plan"],
        "kpis": ["Infrastructure availability", "Provisioning lead time", "Cloud cost & unit economics", "Patch/golden-image currency", "IaC coverage", "Capacity headroom"],
        "cadence": "Platform releases continuous; capacity & cost review monthly; cloud governance quarterly.",
        "stakeholders": ["Engineering teams", "Security", "Finance/FinOps", "Cloud vendors"],
        "tools": ["Cloud providers", "Kubernetes / IaC (Terraform)", "Config & policy-as-code", "Observability"],
    },
    {
        "id": "B4",
        "title": "Cybersecurity & Information Security",
        "objective": "Protect the firm, its clients and its data by maintaining a strong, measurable security posture and the ability to detect, respond to and recover from threats.",
        "subdomains": [
            {"name": "Security Strategy & Governance", "items": [
                "Own (or co-own with the CISO) the security strategy, policies and control framework.",
                "Align to recognized frameworks (e.g., NIST CSF, ISO 27001) and regulatory expectations.",
                "Report security posture and risk to the Board and executive committees.",
            ]},
            {"name": "Identity, Access & Data Protection", "items": [
                "Govern identity and access management, privileged access and zero-trust principles.",
                "Protect data through classification, encryption, DLP and key management.",
            ]},
            {"name": "Threat, Vulnerability & SecOps", "items": [
                "Operate threat detection, monitoring (SOC/SIEM) and vulnerability management.",
                "Run security testing, red-teaming and continuous control validation.",
            ]},
            {"name": "Incident Response & Cyber-Resilience", "items": [
                "Maintain and rehearse the cyber incident-response and recovery plan.",
                "Manage breach readiness, notification and regulatory engagement.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Security policy & control baseline", "Identity & access standards", "SOC / detection & response"],
            "Empower (Teams)": ["Secure-by-design in delivery", "Risk-based exceptions (governed)", "Local control ownership"],
        },
        "deliverables": ["Security strategy & policy set", "Control framework & maturity model", "IR & recovery playbooks", "Board security report"],
        "kpis": ["Critical-vuln remediation SLA", "Patch compliance", "MTTD / MTTR for incidents", "Phishing-test failure rate", "Control-coverage & maturity", "Security incidents (severity-weighted)"],
        "cadence": "SecOps continuous; vulnerability review weekly; IR exercises quarterly; posture review monthly.",
        "stakeholders": ["CISO/Security", "Risk & Compliance", "Legal", "Regulators"],
        "tools": ["SIEM/SOAR", "IAM/PAM", "Vulnerability & EDR", "DLP / encryption / KMS"],
    },
    {
        "id": "B5",
        "title": "Data, Analytics & Artificial Intelligence",
        "objective": "Treat data as a governed asset and turn it into trusted insight, automation and intelligent products \u2014 responsibly and compliantly.",
        "subdomains": [
            {"name": "Data Platform & Engineering", "items": [
                "Provide a modern data platform (ingestion, lakehouse/warehouse, streaming).",
                "Standardize data pipelines, quality and observability.",
            ]},
            {"name": "Data Governance, Privacy & Quality", "items": [
                "Own data governance, ownership, lineage, classification and retention.",
                "Ensure privacy-by-design and lawful, compliant data use with the DPO/Legal.",
            ]},
            {"name": "Analytics, BI & Decision Support", "items": [
                "Deliver self-service BI, metrics and decision-grade analytics.",
                "Embed measurement and experimentation into products.",
            ]},
            {"name": "AI / Machine Learning & Responsible AI", "items": [
                "Build and operate ML/AI and GenAI capabilities with MLOps.",
                "Govern responsible, fair, explainable and compliant AI use.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Data platform & standards", "Governance, privacy & retention", "Responsible-AI guardrails"],
            "Empower (Teams)": ["Domain data products", "Self-service analytics", "Use-case model development"],
        },
        "deliverables": ["Data strategy & platform", "Governance & privacy standards", "Analytics/BI services", "AI/ML platform & guardrails"],
        "kpis": ["Data-quality / completeness", "Platform adoption", "Time-to-insight", "Model performance & drift", "Privacy incidents (zero target)", "AI value delivered"],
        "cadence": "Data governance council monthly; platform delivery continuous; AI review quarterly.",
        "stakeholders": ["Business/data owners", "DPO/Legal", "Risk", "Analytics teams"],
        "tools": ["Data platform / lakehouse", "BI tools", "ML/MLOps platform", "Catalog & governance"],
    },
    {
        "id": "B6",
        "title": "IT Operations, Service Management & Site Reliability",
        "objective": "Keep services available, performant and reliable; deliver great support; and continuously reduce operational toil through SRE and automation.",
        "subdomains": [
            {"name": "Reliability & SRE", "items": [
                "Own availability, SLOs/error budgets and the reliability engineering practice.",
                "Drive observability, capacity and performance engineering.",
                "Reduce toil through automation and self-healing.",
            ]},
            {"name": "Incident, Problem & Major-Incident Management", "items": [
                "Operate incident, problem and major-incident command with clear roles.",
                "Run blameless post-incident reviews and track corrective actions.",
            ]},
            {"name": "Service Management (ITSM)", "items": [
                "Own request, change and service-catalog processes and service levels.",
                "Provide effective L1\u2013L3 support and a productive service desk.",
            ]},
            {"name": "Production Support & NOC", "items": [
                "Run monitoring/NOC, on-call and escalation across the estate.",
                "Protect critical business and market-hours operations.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["SLOs & incident command", "ITSM processes & tooling", "Observability standards"],
            "Empower (Teams)": ["Service ownership (you build it, you run it)", "Runbook automation", "Team SLO tuning"],
        },
        "deliverables": ["SLO framework & error budgets", "Incident/problem process", "Service catalog & SLAs", "Observability platform"],
        "kpis": ["Availability vs. SLO", "MTTR & major-incident count", "Change-success rate", "Toil reduction", "CSAT / first-contact resolution", "Backlog of corrective actions"],
        "cadence": "Ops standups daily; incident reviews per event; service review monthly; on-call 24x7.",
        "stakeholders": ["Engineering teams", "Business operations", "Vendors", "Risk"],
        "tools": ["ITSM platform", "Monitoring/APM", "On-call/alerting", "Automation/runbooks"],
    },
    {
        "id": "B7",
        "title": "Enterprise Applications, Integration & Digital Channels",
        "objective": "Provide reliable core business applications and seamless, secure digital experiences for clients, advisors and employees through well-managed integration.",
        "subdomains": [
            {"name": "Core & Enterprise Applications", "items": [
                "Own core business platforms (e.g., CRM, ERP, finance, HR, operations).",
                "Manage application lifecycle, upgrades, configuration and SaaS governance.",
            ]},
            {"name": "Digital & Customer/Advisor Channels", "items": [
                "Deliver client, advisor and employee digital experiences across web and mobile.",
                "Ensure accessibility, performance and consistent UX.",
            ]},
            {"name": "Integration, APIs & Interoperability", "items": [
                "Own API strategy, integration platform and event-driven architecture.",
                "Govern partner and ecosystem integrations securely.",
            ]},
            {"name": "Workplace & Productivity Technology", "items": [
                "Provide collaboration, endpoint and workplace technology.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["API & integration standards", "SaaS & application governance", "UX & accessibility standards"],
            "Empower (Teams)": ["Product feature delivery", "Channel-specific optimization", "Local app configuration"],
        },
        "deliverables": ["Application portfolio map", "API/integration platform & standards", "Digital channel roadmap", "Workplace technology baseline"],
        "kpis": ["Application availability & performance", "API adoption & reliability", "Digital adoption / NPS", "Integration lead time", "SaaS rationalization", "Accessibility compliance"],
        "cadence": "Product delivery continuous; portfolio review quarterly; SaaS governance monthly.",
        "stakeholders": ["Business/product owners", "Clients/advisors", "Vendors", "Security"],
        "tools": ["Integration/API platform", "CRM/ERP suites", "Web/mobile stack", "Endpoint management"],
    },
    {
        "id": "B8",
        "title": "Technology Risk, Regulatory Compliance & Controls",
        "objective": "Operate technology within risk appetite and meet all regulatory and control obligations as an accountable first line of defense.",
        "subdomains": [
            {"name": "Technology Risk Management", "items": [
                "Maintain the technology risk register, appetite, controls and remediation.",
                "Assess risk in change, architecture and third-party decisions.",
            ]},
            {"name": "Regulatory & Compliance Obligations", "items": [
                "Map and meet applicable regulatory obligations (e.g., books-and-records, data, resilience, privacy).",
                "Support examinations, regulatory change and attestations.",
            ]},
            {"name": "Controls, Audit & Assurance", "items": [
                "Operate IT general controls (ITGC), evidence and control testing.",
                "Manage internal/external audit findings and timely remediation.",
            ]},
            {"name": "Governance & Policy", "items": [
                "Own technology policies, standards and exception governance.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Risk framework & appetite", "ITGC & control library", "Policy & exception governance"],
            "Empower (Teams)": ["Control ownership in delivery", "Risk-based decisions (recorded)", "Self-assessment"],
        },
        "deliverables": ["Technology risk register", "Control framework & evidence", "Regulatory obligations map", "Audit remediation tracker"],
        "kpis": ["Open high/critical risks & aging", "Control pass-rate", "Audit findings & on-time closure", "Regulatory commitments met", "Policy exceptions & aging"],
        "cadence": "Risk & control review quarterly; controls testing per calendar; audit tracking monthly.",
        "stakeholders": ["CRO/Risk", "Compliance", "Internal Audit", "Regulators"],
        "tools": ["GRC platform", "Control-testing tooling", "Policy portal"],
    },
    {
        "id": "B9",
        "title": "Operational Resilience, Business Continuity & Disaster Recovery",
        "objective": "Ensure the firm can prevent, withstand, recover from and learn from disruption to important business services within agreed tolerances.",
        "subdomains": [
            {"name": "Operational Resilience", "items": [
                "Identify important business services, set impact tolerances and map dependencies.",
                "Run severe-but-plausible scenario testing and remediate vulnerabilities.",
            ]},
            {"name": "Business Continuity (BCP)", "items": [
                "Maintain continuity plans for technology-dependent services.",
                "Coordinate crisis management and executive communications.",
            ]},
            {"name": "Disaster Recovery (DR)", "items": [
                "Define RTO/RPO and maintain recoverable, tested DR capability.",
                "Run regular DR tests and failover exercises with evidence.",
            ]},
            {"name": "Backup & Data Protection", "items": [
                "Ensure immutable, tested backups and recovery for critical data.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Resilience framework & tolerances", "DR standards (RTO/RPO)", "Backup & recovery policy"],
            "Empower (Teams)": ["Service-level recovery design", "App runbooks & failover", "Local recovery testing"],
        },
        "deliverables": ["Important-business-service map", "Resilience & scenario test results", "DR plans & test evidence", "Backup/recovery standards"],
        "kpis": ["RTO/RPO achievement in tests", "DR test pass-rate & frequency", "Impact-tolerance breaches", "Backup success & restore tests", "Open resilience gaps"],
        "cadence": "DR tests semi-annual; resilience scenarios annual; backup verification monthly.",
        "stakeholders": ["COO/Business", "Risk & Compliance", "Regulators", "Vendors"],
        "tools": ["DR/backup tooling", "Resilience/BCP platform", "Runbook automation"],
    },
    {
        "id": "B10",
        "title": "Vendor, Sourcing & Technology Asset Management",
        "objective": "Source, govern and optimize the third-party technology ecosystem and assets to deliver value, manage risk and ensure resilience.",
        "subdomains": [
            {"name": "Sourcing & Vendor Strategy", "items": [
                "Define sourcing strategy (build/buy/partner) and preferred-vendor approach.",
                "Lead major selections, negotiations and contracts with Procurement/Legal.",
            ]},
            {"name": "Third-Party Risk & Performance", "items": [
                "Govern third-party/cloud concentration, resilience and exit strategies.",
                "Run vendor performance, SLA and QBR management.",
            ]},
            {"name": "Software & Hardware Asset Management", "items": [
                "Maintain accurate asset inventories (SAM/HAM) and license compliance.",
                "Optimize SaaS portfolio and eliminate redundant spend.",
            ]},
            {"name": "Contracts & Lifecycle", "items": [
                "Manage renewals, obligations and end-of-life transitions.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Vendor & sourcing policy", "Third-party risk standards", "Asset/license governance"],
            "Empower (Teams)": ["Tool requests within catalog", "Vendor engagement (governed)", "Usage optimization"],
        },
        "deliverables": ["Sourcing strategy & vendor map", "Third-party risk & exit plans", "Asset & license register", "Vendor scorecards"],
        "kpis": ["Vendor SLA attainment", "Third-party risk closure", "License-compliance & savings", "Concentration-risk posture", "Contract-renewal timeliness"],
        "cadence": "Vendor QBRs quarterly; third-party risk reviews per tier; asset reconciliation quarterly.",
        "stakeholders": ["Procurement", "Legal", "Risk", "Finance", "Vendors"],
        "tools": ["Vendor/TPRM platform", "SAM/HAM tooling", "Contract management"],
    },
    {
        "id": "B11",
        "title": "Technology Finance, FinOps & Investment Portfolio",
        "objective": "Plan, allocate and optimize the technology investment to maximize business value, transparency and cost efficiency.",
        "subdomains": [
            {"name": "Budget & Financial Management", "items": [
                "Own the technology budget (capex/opex), forecasting and variance management.",
                "Provide cost transparency by service, product and business unit.",
            ]},
            {"name": "Investment & Portfolio Governance", "items": [
                "Govern the investment portfolio, business cases and value realization.",
                "Prioritize across run, change and innovation within the envelope.",
            ]},
            {"name": "FinOps & Cost Optimization", "items": [
                "Operate FinOps for cloud and SaaS unit-economics and savings.",
                "Drive value engineering and rationalization.",
            ]},
            {"name": "Value & Benefits Realization", "items": [
                "Track outcomes and benefits against business cases.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Budget & investment governance", "Cost-transparency model", "FinOps standards"],
            "Empower (Teams)": ["Team-level cost ownership", "Optimization decisions", "Benefit tracking"],
        },
        "deliverables": ["Technology budget & forecast", "Investment portfolio & business cases", "FinOps reporting", "Benefits-realization tracker"],
        "kpis": ["Budget variance (plan vs. actual)", "Run/change/innovate mix", "Cloud/SaaS savings realized", "Unit cost trends", "Benefits realized vs. case"],
        "cadence": "Budget cycle annual; spend & forecast review monthly; investment council quarterly.",
        "stakeholders": ["CFO/Finance", "ExCo", "Business owners", "PMO"],
        "tools": ["TBM/FinOps tooling", "Portfolio/PPM", "Finance systems"],
    },
    {
        "id": "B12",
        "title": "Engineering Organization, Talent & Culture",
        "objective": "Build and lead a high-performing, engaged and continuously learning technology organization with the right structure, skills and culture.",
        "subdomains": [
            {"name": "Organization Design & Operating Model", "items": [
                "Design the technology org (product/platform/CoE/shared services) and spans/layers.",
                "Define roles, career frameworks and engineering levels.",
            ]},
            {"name": "Talent, Skills & Workforce", "items": [
                "Own attraction, retention, succession and strategic workforce planning for technology.",
                "Drive reskilling/upskilling (cloud, security, data, AI) and build-vs-buy talent.",
                "Manage sourcing mix of employees, partners and contingent staff.",
            ]},
            {"name": "Engineering Culture & Ways of Working", "items": [
                "Cultivate a culture of ownership, quality, safety and continuous improvement.",
                "Embed inclusive, psychologically safe, high-trust teams.",
            ]},
            {"name": "Leadership & Performance", "items": [
                "Develop technology leaders; set goals, feedback and recognition.",
            ]},
        ],
        "global_local": {
            "Standardize (Enterprise)": ["Career & leveling framework", "Talent & succession process", "Ways-of-working principles"],
            "Empower (Teams)": ["Team norms & autonomy", "Hiring within framework", "Local recognition"],
        },
        "deliverables": ["Technology org design", "Workforce & skills plan", "Career framework", "Culture & engagement plan"],
        "kpis": ["Engagement / eNPS", "Regretted attrition", "Critical-skill coverage", "Succession readiness", "Time-to-hire", "Internal-fill rate"],
        "cadence": "Org & talent review semi-annual; workforce plan annual; engagement pulse quarterly.",
        "stakeholders": ["HR", "Engineering leaders", "Finance", "Business partners"],
        "tools": ["HRIS / talent tools", "Skills & learning platforms", "Engagement tooling"],
    },
]

# ---------------------------------------------------------------------------
# PART C — OPERATING MODEL & GOVERNANCE
# ---------------------------------------------------------------------------

OPERATING_MODEL = {
    "Technology operating model (product + platform + governance)": [
        "Product-aligned teams own outcomes for business and customer/advisor journeys end-to-end.",
        "Platform & infrastructure teams provide self-service, paved-road capabilities at scale.",
        "Centres of Expertise (architecture, security, data, SRE, FinOps) set standards and uplift capability.",
        "Shared services and a service desk deliver efficient run-and-support operations.",
        "The Head of Technology integrates all of these under one strategy, architecture and governance.",
    ],
    "Sourcing & delivery principles": [
        "\u2018You build it, you run it\u2019 \u2014 teams own reliability and security of what they ship.",
        "Buy commodity, build differentiating; partner where it accelerates value.",
        "Cloud-first and API-first, with resilience, security and FinOps engineered in.",
        "Standardize the paved road; allow governed exceptions with recorded rationale.",
    ],
    "Standardize centrally vs. empower teams": [
        "Standardize what protects security, resilience, compliance, interoperability and cost.",
        "Empower teams on design, delivery and optimization within clear guardrails.",
        "Rule of thumb: \u2018Govern the what and the guardrails; delegate the how.\u2019",
    ],
}

RACI_COLUMNS = ["Activity / Decision", "Head of Tech (CTO)", "CEO/Board Cmte", "Eng/Platform Leads", "Business/Product", "Risk/Sec/Compliance"]
RACI_ROWS = [
    ["Technology strategy & roadmap", "A/R", "A", "C", "C", "I"],
    ["Enterprise architecture & standards", "A/R", "I", "R", "C", "C"],
    ["Major investment & build-vs-buy", "A/R", "A", "C", "C", "I"],
    ["Software delivery & releases", "A", "I", "R", "C", "C"],
    ["Cloud & infrastructure platform", "A", "I", "R", "I", "C"],
    ["Cybersecurity posture & policy", "A", "A", "C", "I", "R"],
    ["Production availability & incidents", "A", "I", "R", "C", "C"],
    ["Technology risk & controls", "A", "C", "R", "I", "R"],
    ["Operational resilience & DR", "A/R", "A", "R", "C", "C"],
    ["Vendor selection & third-party risk", "A", "C", "C", "C", "R"],
    ["Technology budget & FinOps", "A/R", "A", "C", "C", "I"],
    ["Org design & key technology hires", "A/R", "C", "R", "I", "I"],
]
RACI_LEGEND = "R = Responsible (does the work) | A = Accountable (owns the outcome) | C = Consulted | I = Informed"

CADENCE_COLUMNS = ["Rhythm", "Forum / Routine", "Purpose", "Key Outputs"]
CADENCE_ROWS = [
    ["Daily", "Ops & incident standup; on-call; security triage", "Run-the-estate execution", "Service & risk status"],
    ["Weekly", "Leadership team; delivery & vulnerability review", "Steer delivery, ops & security", "Decisions, risk actions"],
    ["Bi-weekly", "Architecture Review Board; change advisory", "Architecture & change governance", "ADRs, approved changes"],
    ["Monthly", "Tech scorecard; spend/FinOps; service review", "Performance, cost & reliability", "Scorecard, forecast, actions"],
    ["Quarterly", "Business reviews; portfolio/investment council; risk & resilience; vendor QBRs", "Strategy, value & risk alignment", "QBR pack, roadmap, risk updates"],
    ["Annual", "Strategy & architecture; budget; DR & resilience tests; talent review", "Plan, invest, assure, develop", "Strategy, budget, test evidence"],
    ["Event-driven", "Major incident command; cyber event; M&A; regulatory change", "Respond to disruption & change", "Incident & response records"],
]

# ---------------------------------------------------------------------------
# PART D — COMPETENCIES & SUCCESS PROFILE
# ---------------------------------------------------------------------------

COMPETENCIES = {
    "Strategic & business competencies": [
        "Business & commercial acumen \u2014 connects technology to value and growth.",
        "Technology vision and strategic foresight.",
        "Financial literacy, investment and FinOps stewardship.",
        "Data- and evidence-based decision-making.",
    ],
    "Leadership & interpersonal": [
        "Executive presence and influence with the Board and C-suite.",
        "Stakeholder management and trusted-advisor credibility.",
        "Change leadership, resilience and decisiveness under pressure.",
        "Talent multiplier \u2014 builds and inspires high-performing teams.",
    ],
    "Technical & domain mastery": [
        "Depth across software, cloud/infrastructure, data/AI and security.",
        "Modern engineering, product and SRE practices at scale.",
        "Enterprise architecture and large-scale modernization.",
        "Program delivery and operational excellence.",
    ],
    "Risk, regulatory & integrity": [
        "Financial-services regulatory and risk literacy.",
        "Security, resilience and controls mindset.",
        "Integrity, sound judgment and ethical use of technology and AI.",
        "Crisis management and incident command.",
    ],
}

PROFICIENCY_NOTE = (
    "Recommended profile: strategic/business and leadership competencies at 'Expert/Strategic'; "
    "technical and risk/regulatory mastery at 'Advanced/Expert'; with demonstrated experience "
    "leading technology at scale in a regulated, security-sensitive environment."
)

# ---------------------------------------------------------------------------
# PART E — PERFORMANCE, ACCOUNTABILITY & ONBOARDING
# ---------------------------------------------------------------------------

SCORECARD_COLUMNS = ["Perspective", "Representative KPIs", "Illustrative Target"]
SCORECARD_ROWS = [
    ["Business value", "Roadmap delivery; benefits realized; digital adoption", "On plan / >90% delivered"],
    ["Delivery & quality", "Deployment frequency; lead time; change-failure rate", "Elite/High (DORA)"],
    ["Reliability", "Availability vs. SLO; MTTR; major incidents", ">99.9% / declining"],
    ["Security & resilience", "Vuln remediation SLA; DR test pass; incidents", "In SLA / 100% pass"],
    ["Risk & compliance", "Audit findings closed; controls pass-rate; reg commitments", "100% on time"],
    ["Cost & efficiency", "Budget variance; cloud/SaaS savings; unit cost", "On budget / improving"],
    ["People & culture", "Engagement; regretted attrition; critical-skill coverage", "Top-quartile / declining attrition"],
]

PLAN_30_60_90 = {
    "First 30 days \u2014 Listen & Learn": [
        "Meet CEO/ExCo, Board committee sponsors, leadership team and key business stakeholders.",
        "Assess strategy, architecture, estate, delivery, security and resilience posture.",
        "Review the technology scorecard, risks, audit/regulatory status and budget.",
        "Map stakeholders, critical systems and quick-win opportunities.",
    ],
    "31\u201360 days \u2014 Diagnose & Align": [
        "Validate priorities against business strategy; confirm the technology agenda.",
        "Identify capability, security, resilience and delivery gaps and critical risks.",
        "Draft the technology strategy on a page and target operating model.",
        "Align with CEO/CFO/CRO and business leaders on direction and investment.",
    ],
    "61\u201390 days \u2014 Plan & Mobilize": [
        "Publish the technology strategy, OKRs, standards and governance cadence.",
        "Launch priority initiatives and quick wins; set the scorecard baseline.",
        "Confirm budget, resourcing, sourcing and the transformation roadmap.",
        "Establish reporting to the Board Technology/Risk Committee.",
    ],
}

# ---------------------------------------------------------------------------
# PART F — APPENDICES
# ---------------------------------------------------------------------------

DOS_DONTS = {
    "Do": [
        "Lead with business outcomes, security and resilience together.",
        "Standardize the paved road; empower teams within clear guardrails.",
        "Engineer for reliability, security and cost from day one.",
        "Make decisions with data; record architecture and risk decisions.",
        "Invest in platforms, talent and culture ahead of need.",
    ],
    "Don't": [
        "Don't bypass change, security or risk controls under delivery pressure.",
        "Don't allow uncontrolled tool/vendor sprawl or shadow IT.",
        "Don't treat security, resilience or compliance as an afterthought.",
        "Don't over-centralize to the point of killing team ownership and speed.",
        "Don't adopt emerging tech (incl. AI) without guardrails and governance.",
    ],
}

GLOSSARY = [
    ("CTO / CIO", "Chief Technology / Information Officer \u2014 enterprise technology leadership."),
    ("EA", "Enterprise Architecture \u2014 target-state design and standards."),
    ("ADR", "Architecture Decision Record."),
    ("SDLC", "Software Development Life Cycle."),
    ("CI/CD", "Continuous Integration / Continuous Delivery."),
    ("DORA", "DevOps Research & Assessment delivery metrics."),
    ("SRE", "Site Reliability Engineering."),
    ("SLO / SLA", "Service-Level Objective / Agreement."),
    ("MTTR / MTTD", "Mean Time To Recover / Detect."),
    ("IaC", "Infrastructure as Code."),
    ("FinOps", "Cloud financial management / cost optimization."),
    ("SIEM / SOC", "Security info & event mgmt / Security Operations Center."),
    ("IAM / PAM", "Identity & Access / Privileged Access Management."),
    ("RTO / RPO", "Recovery Time / Point Objective."),
    ("BCP / DR", "Business Continuity Planning / Disaster Recovery."),
    ("ITGC", "IT General Controls."),
    ("TPRM", "Third-Party Risk Management."),
    ("MLOps", "Machine-Learning Operations."),
    ("RACI", "Responsible, Accountable, Consulted, Informed."),
]

TEMPLATES = [
    "Technology strategy on a page",
    "Target-state architecture & roadmap template",
    "Architecture Decision Record (ADR)",
    "Engineering standards & definition-of-done",
    "Release & change record template",
    "Incident & major-incident post-mortem",
    "Technology risk register & control log",
    "Operational-resilience & DR test plan",
    "Vendor selection & third-party risk assessment",
    "Technology budget & investment business case",
    "Board Technology/Risk Committee reporting pack",
    "30-60-90 day onboarding plan",
]

PARTS = [
    ("Part A", "Role Foundation \u2014 Purpose, Mandate, Reporting & Resources"),
    ("Part B", "Core Functional Domains \u2014 End-to-End Responsibilities"),
    ("Part C", "Operating Model, Governance, RACI & Management Routines"),
    ("Part D", "Competencies & Success Profile"),
    ("Part E", "Performance, Accountability & 30-60-90 Onboarding"),
    ("Part F", "Appendices \u2014 Do's & Don'ts, Glossary, Templates"),
]



# ---------------------------------------------------------------------------
# OPTIONAL: Reporting structure / organization (rendered if present)
# ---------------------------------------------------------------------------
ORG_REPORTS_TO = ("CEO / COO  \u2022  Governance: Board Technology / Risk Committee  \u2022  "
                  "Member, Executive Committee")
ORG_TOP = "Head of Technology (Chief Technology Officer)"
ORG_GROUPS = {
    "Build \u2014 Engineering & Delivery": [
        "Software Engineering & Product Delivery",
        "Enterprise Applications & Integration",
        "Enterprise Architecture",
    ],
    "Run \u2014 Platforms & Operations": [
        "Infrastructure, Cloud & Platform Engineering",
        "IT Operations, Service Mgmt & SRE",
        "Data, Analytics & AI",
    ],
    "Protect & Govern": [
        "Cybersecurity (CISO)*",
        "Technology Risk & Controls",
        "PMO, Vendor & Technology Finance (FinOps)",
    ],
}
ORG_DOTTED = ("* CISO may be a direct report or a strong dotted-line partnership depending on firm "
              "structure. Business-unit technology leads / Business Relationship Managers align to "
              "the Head of Technology via a dotted line.")

# ---------------------------------------------------------------------------
# OPTIONAL: Resources & investment envelope (rendered if present)
# ---------------------------------------------------------------------------
RESOURCES_COLUMNS = ["Resource dimension", "What the role controls", "Illustrative shape"]
RESOURCES_ROWS = [
    ["People", "The engineering & technology organization plus partners", "Blend of FTE, managed-service & contingent talent"],
    ["Budget", "The technology capex + opex envelope", "Run / Change / Innovate investment mix"],
    ["Spend mix", "Allocation across keep-the-lights-on vs. growth", "~60% Run \u00b7 30% Change \u00b7 10% Innovate (illustrative)"],
    ["Application estate", "Full application portfolio lifecycle", "Core, enterprise, digital & integration apps"],
    ["Infrastructure", "Cloud, data-center, network & endpoints", "Cloud-first hybrid platform"],
    ["Data & AI", "Enterprise data platform & governed AI", "Governed data products & models"],
    ["Third parties", "The vendor & cloud ecosystem", "Tiered, concentration- & resilience-managed"],
]
RESOURCES_NOTE = ("Figures are illustrative placeholders to show the shape of the envelope; actual "
                  "numbers are set in the annual budget and workforce plan.")
