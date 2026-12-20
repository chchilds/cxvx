"""Canonical facts for Chris Childs career documents.

Sources: public LinkedIn https://www.linkedin.com/in/chrischildsraleigh
(retrieved 3 Dec 2026), resume v14 on https://github.com/chchilds/cxvx/pull/9,
and open PRs in this repository. LinkedIn wins on location, titles, dates,
headlines, and same-role wording when they differ, except CCNP validity
dates Chris confirmed on 8 December 2026. Nothing here invents
employment, awards, or customer TCV / pipeline figures.
"""

from __future__ import annotations

AS_OF = "December 2026"
VERSION = "v18"
LINKEDIN_RETRIEVED = "3 December 2026"

NAME = "Christopher E. Childs"
NAME_SHORT = "Chris Childs"
# LinkedIn headline, lightly punctuated for the resume header.
HEADLINE = (
    "Premium Services Expert  ·  Strategic Software and Services Architect/Specialist  ·  Cisco Sales Champion"
)

# LinkedIn profile location. No street address is on LinkedIn. The v14 Raleigh
# street address is omitted from the header because it conflicts with Kansas City.
ADDRESS = "Kansas City, Kansas"
PHONE = "(919) 523-8426"
EMAIL_CISCO = "Chchilds@cisco.com"
EMAIL_PERSONAL = "Chris.E.Childs@gmail.com"
LINKEDIN_TEXT = "linkedin.com/in/chrischildsraleigh"
LINKEDIN_URL = "https://www.linkedin.com/in/chrischildsraleigh"

LOCATION_CURRENT = "Kansas City, KS"
COMPANY = "Cisco Systems, Inc."

SUMMARY = (
    "Customer-focused Cisco combined seller and solutions engineer based in Kansas City, "
    "Kansas, with 14+ years at Cisco spanning premium services, strategic software, "
    "Enterprise Agreements, and pre-sales architecture. Designs consumption models that "
    "attach CX Enterprise Agreements (CXEA), Expert Care, Lifecycle Services, and Advanced "
    "Services to software ELAs — and converts that design work into competitive wins across "
    "security, collaboration, data center, wireless, and enterprise networking."
)

LOCATION_NOTE = (
    "Header uses Kansas City, Kansas from the LinkedIn profile "
    f"({LINKEDIN_RETRIEVED}). The Combined Seller role location on LinkedIn is United States; "
    "these documents put Kansas City, KS on that current seat because it matches the profile. "
    "Resume v14 / PR #9 used 6507 Glendower Rd, Raleigh, NC 27613; that street address is "
    "omitted because it conflicts with the LinkedIn location. Phone is unchanged from v14 "
    "(not listed on LinkedIn)."
)

ROLES = [
    {
        "title": "EA Architect and Premium Service Seller — Combined Seller",
        "dates": "August 2023 – Present",
        "company": COMPANY,
        "location": "Kansas City, KS",
        "linkedin_line": (
            "Combo King — Cisco's unique Premium Service and Strategic Software Architect, "
            "CXEAs, Expert Care, LCS, and AS offers."
        ),
        "bullets": [
            "Combined seller for Cisco Premium Services and Strategic Software: architect CX Enterprise Agreements (CXEAs), Expert Care, Lifecycle Services (LCS), and Advanced Services (AS) as a single customer motion.",
            "Design software-plus-services consumption models that attach Premium Services to Enterprise Agreements and drive recurring-revenue, True Forward, and high-adoption outcomes.",
            "Partner with account teams, partners, and customers to position One Cisco architectures across networking, security, collaboration, and data center software.",
            "Produce Enterprise Agreement and CX services-attach collateral — proposal decks, deal-financial analysis, and seller one-pagers — so account teams can quote software and services as one motion.",
            "Recognized as a Cisco Sales Champion and GSX winner for software and services sales; completed IMPACT Ready IC's (Aug 2023) and FY24 Services Sales (Oct 2023).",
        ],
    },
    {
        "title": "Strategic Software Sales Specialist",
        "dates": "October 2019 – Present",
        "company": COMPANY,
        "location": "Denver, CO",
        "note": "Concurrent with the Combined Seller role from August 2023. Both titles are current on LinkedIn.",
        "bullets": [
            "Lead strategic software sales for Enterprise Agreements, ELA consumption, and subscription / recurring-revenue offers across Cisco’s software portfolio.",
            "Named FY22 Americas Sales Champion, Services & Software — recognized among Cisco’s top Americas software and services sellers.",
            "Translate security, collaboration, networking, and data center software into customer consumption and adoption plans; completed Cisco Recurring Revenue Metrics (Feb 2022).",
            "Carry forward SE-honed competitive displacement skills — SD-WAN, Meraki, security, contact center, and API/scripting use cases — into software-led deals.",
        ],
    },
    {
        "title": "Systems Engineer",
        "dates": "January 2015 – October 2019",
        "company": COMPANY,
        "location": "Raleigh, NC",
        "bullets": [
            "Technical and engineering coordination for Cisco Select healthcare, financial, and manufacturing accounts based in South Carolina. Competitive wins in security, collaboration, data center, wireless, enterprise, management, and software, delivered with Advanced Services or partner-led engagements.",
            "Drove blended 100% ELA / software consumption spanning UC, ONE (C1), and Security; used CloudCenter, ACI, and UCS Director in competitive data-center-to-cloud conversations modeled on Cisco-on-Cisco catalog offerings.",
            "SE of multiple quarters in Commercial; seven Carolina Select customers; customer-referenced architectures, EBCs, Global CRO travel, Cisco Live Expo for LED / UPOE with CREE, plus scripting and API use cases.",
            "Major wins in SD-WAN, Meraki, Security portfolio, and Contact Center; full post-sales and customer-excellence focus.",
        ],
    },
    {
        "title": "Network Consulting Engineer",
        "dates": "March 2013 – January 2015",
        "company": COMPANY,
        "location": "Raleigh-Durham, NC",
        "bullets": [
            "Data-center design and implementation of WAAS and ACE for production environments (HLD, LLD, Network Implementation Plan); 90%+ customer-facing time; six Advanced Services enterprise customers; UCS support and deployment; on-site knowledge transfers with TAC and BU partners.",
            "Configured and optimized data-center networks; planning and deliverables for project management; high customer response and satisfaction feedback.",
        ],
    },
    {
        "title": "Network Engineer",
        "dates": "May 2012 – March 2013",
        "company": COMPANY,
        "location": "Raleigh-Durham, NC",
        "bullets": [
            "NOC incident handling for Cisco premier customers (Remedy, Cisco MAP, TAC) in Remote Management Services: LAN/WLAN, Nexus 7000 NX-OS, ASR5k 3G, ASR9k IOS XR LTE, backhaul, TACACS+/ACS, IronPort, IPsec/VPN, BGP/OSPF/EIGRP; built handover, outage-mailer, and NMS-access processes with SLA/SLO reporting.",
            "Configured and resolved LAN/WLAN connectivity for Cisco premier customers; global customer support including data-center RMS for a mobile wireless provider; developed web interface for interactive shift and incident handover.",
        ],
    },
]

EARLIER = [
    {
        "title": "Realtor",
        "org": "ERA and Smart Choice Realty",
        "location": "Raleigh-Durham, NC",
        "dates": "January 2006 – May 2012",
        "text": "Created and maintained a website and email server for a large real-estate firm; client database search, digital photo uploads, PDF contracts, and e-sign / image storage.",
    },
    {
        "title": "Geek Squad and Sales Associate",
        "org": "Best Buy",
        "location": "Raleigh-Durham, NC",
        "dates": "January 2004 – January 2006",
        "text": "Computer department: customer sales and technical assistance with home and small-business networking; MVP award for Exemplary Service.",
    },
    {
        "title": "General Manager",
        "org": "Papa John’s",
        "location": "Raleigh-Durham, NC",
        "dates": "January 2000 – January 2004",
        "text": "Verified and troubleshot end-device and credit-card connectivity; customer database upkeep; synced in-store coupons to web ordering; productivity / P&L and inventory reporting.",
    },
]

EDUCATION = [
    {
        "school": "East Carolina University",
        "credential": "B.S., Industrial Technology",
        "dates": "2014 – 2016",
        "note": "ECU: recruiting for Cisco Advanced Services internships.",
    },
    {
        "school": "Wake Technical Community College",
        "credential": "A.S., Networking, GPA 3.7",
        "dates": "2011 – 2013",
        "note": "Wake Tech: Honors; Cisco CCNP coursework. Student leader / peer tutor; Disability Support Services presentation on transitioning for students with disabilities.",
    },
    {
        "school": "North Carolina State University",
        "credential": "Biology / Biological Sciences",
        "dates": "1997 – 2001",
        "note": "NCSU: listed on LinkedIn with no degree or credential.",
    },
]

# Chris confirmed 8 Dec 2026: CCNP Data Center and CCNP Enterprise valid
# through December 8, 2029. CCNP Enterprise maps to the former CCNP R&S listing.
# LinkedIn still showed Jul 2017 expiry; these dates follow Chris, not LinkedIn.
CERTS_CURRENT_LABEL = "Cisco professional"
CERTS_CURRENT = (
    "CCNP Enterprise (formerly Routing & Switching; issued Oct 2012, valid through December 8, 2029); "
    "CCNP Data Center (issued Apr 2013, valid through December 8, 2029)."
)
SALES_ENABLEMENT = (
    "FY24 Services Sales (Oct 2023); IMPACT Ready IC's (Aug 2023); "
    "Cisco Recurring Revenue Metrics (Feb 2022); Designing Cisco Enterprise Networks (Dec 2020)."
)
CERTS_ADDITIONAL = (
    "VMware (on LinkedIn): VCP 6 DCV (no dates listed); VCP 5.5 DCV (Jun 2014 – Jul 2016). "
    "From resume v14, not on the retrieved LinkedIn certs list: CCDP Design; CCNA Voice; "
    "CCIE Data Center written passed (lab date Nov 2017)."
)

SKILLS = [
    (
        "Software & services sales",
        "Enterprise Agreements / ELA, CXEA, Premium Services, Expert Care, LCS / PS-Subscription, Advanced Services, consumption modeling, recurring revenue, True Forward, One Cisco",
    ),
    (
        "Architecture",
        "SD-WAN, Meraki, Security portfolio, Contact Center / UC, ACI, UCS, CloudCenter, wireless, campus / WAN, UPOE",
    ),
    (
        "Engineering",
        "Routing & switching (BGP, OSPF, EIGRP, STP/VLANs), NX-OS / IOS / IOS XR, ASA / IronPort, IPsec VPN, QoS, IPv6, packet analysis",
    ),
    (
        "Automation & tools",
        "Scripting and Cisco APIs, Wireshark, SNMP, Remedy, documentation, customer-referenced architectures",
    ),
    (
        "Personal",
        "Customer-facing, multi-account ownership, solution-oriented, communicative, time management, flexible",
    ),
]

MOTIONS = [
    {
        "name": "CX Enterprise Agreement (CXEA) + software ELA",
        "text": "Architect software-plus-services consumption so Premium Services attach to the Enterprise Agreement rather than sitting as a follow-on quote.",
    },
    {
        "name": "Expert Care, Lifecycle Services / PS-Subscription, Advanced Services",
        "text": "Position Support, PS-Sub (formerly LCS), and PS-Transactional as distinct vehicles: keep-it-running, govern-advise-measure, and defined-scope hands-on work.",
    },
    {
        "name": "Recurring revenue and True Forward",
        "text": "Design adoption and True Forward outcomes into the commercial model, not as a back-end cleanup.",
    },
    {
        "name": "Services attach on product-led deals",
        "text": "Partner with account teams so software and CX services quote on the same close date, with a documented exception path when a customer refuses attach.",
    },
]

# Open PRs in this public repo. These are seller/proposal materials, not
# attested closed wins. Do not copy TCV or pipeline figures into the resume.
WORK_SAMPLES = [
    {
        "pr": 16,
        "title": "Polaris Inc Cisco EA proposal (EAMP 9354137)",
        "kind": "Enterprise Agreement adder proposal deck",
        "url": "https://github.com/chchilds/cxvx/pull/16",
    },
    {
        "pr": 15,
        "title": "Tallgrass H1 Services Remediation Action Plan",
        "kind": "Regional services-attach action plan",
        "url": "https://github.com/chchilds/cxvx/pull/15",
    },
    {
        "pr": 13,
        "title": "Hallmark Cards Cisco Enterprise Agreement proposal PPTX",
        "kind": "EA 3.0 proposal deck",
        "url": "https://github.com/chchilds/cxvx/pull/13",
    },
    {
        "pr": 12,
        "title": "Halifax Health DFA Enterprise Agreement PPTX (Proposal 9322988)",
        "kind": "Deal-financial-analysis EA deck",
        "url": "https://github.com/chchilds/cxvx/pull/12",
    },
    {
        "pr": 10,
        "title": "PS-Sub / LCS abilities one-pager PDF",
        "kind": "Seller conversation sheet (Cisco Confidential)",
        "url": "https://github.com/chchilds/cxvx/pull/10",
    },
    {
        "pr": 9,
        "title": "Update Chris Childs 2026 resume with recent Cisco seller roles",
        "kind": "Resume v14 source",
        "url": "https://github.com/chchilds/cxvx/pull/9",
    },
    {
        "pr": 8,
        "title": "Add Cisco Tallgrass Region RIS Assessment execution plan",
        "kind": "RIS execution plan",
        "url": "https://github.com/chchilds/cxvx/pull/8",
    },
    {
        "pr": 7,
        "title": "Add Halifax Health Enterprise Agreement PPTX (Proposal 9327623)",
        "kind": "EA proposal deck",
        "url": "https://github.com/chchilds/cxvx/pull/7",
    },
    {
        "pr": 4,
        "title": "Add Hallmark Cards Enterprise Agreement summary PowerPoint",
        "kind": "EA summary deck",
        "url": "https://github.com/chchilds/cxvx/pull/4",
    },
    {
        "pr": 1,
        "title": "Add Seaboard Foods Enterprise Agreement summary PowerPoint",
        "kind": "EA summary deck",
        "url": "https://github.com/chchilds/cxvx/pull/1",
    },
]

BIO_PARAS = [
    (
        f"{NAME} is a Cisco Premium Services and Strategic Software combined seller "
        f"based in Kansas City, Kansas. He designs CX Enterprise Agreements, Expert Care, "
        f"Lifecycle Services, and Advanced Services as a single customer motion, attaching "
        f"those services to software Enterprise Agreements rather than treating them as a "
        f"follow-on quote."
    ),
    (
        "Chris has been at Cisco since May 2012. He moved from Remote Management Services "
        "and Advanced Services consulting into a Carolina Select Systems Engineer role, then "
        "into Strategic Software Sales (October 2019–present, Denver) and the Combined Seller / "
        "EA Architect seat (August 2023–present). He was named FY22 Americas Sales Champion, "
        "Services & Software, and is a Cisco Sales Champion and GSX winner for software and "
        "services sales."
    ),
    (
        "Earlier Cisco work includes competitive displacements in SD-WAN, Meraki, security, "
        "and contact center; blended ELA consumption across UC, ONE, and Security; and "
        "production data-center design and implementation of WAAS, ACE, and UCS. He holds "
        "a B.S. in Industrial Technology from East Carolina University (2014–2016) and an A.S. "
        "in Networking from Wake Technical Community College (GPA 3.7, 2011–2013). "
        "LinkedIn also lists Biology / Biological Sciences at North Carolina State University "
        "(1997–2001) with no degree shown. "
        "CCNP Enterprise (formerly Routing & Switching) and CCNP Data Center are valid through "
        "December 8, 2029 (Chris confirmed 8 December 2026). "
        "CCDP, CCNA Voice, and CCIE Data Center written are on the 2026 resume and were not "
        "on the retrieved LinkedIn certs list."
    ),
]

OPEN_QUESTIONS = [
    "Confirm a mailing address if the v14 Raleigh street address should be replaced rather than dropped.",
    "CCNP Enterprise and CCNP Data Center are listed valid through December 8, 2029 per Chris (8 December 2026). LinkedIn still showed July 2017 expiry.",
    "CCDP, CCNA Voice, and CCIE Data Center written were not on the retrieved LinkedIn certs list; they remain as resume-v14 extras.",
    "LinkedIn About is an older engineer blurb; the seller professional summary from v14 was kept. Paste a new About if it should replace the summary.",
    "LinkedIn skills page was gated; skills were not changed.",
    "LinkedIn lists North Carolina State University, Biology / Biological Sciences, 1997–2001, with no degree. Confirm whether that line should stay.",
]
