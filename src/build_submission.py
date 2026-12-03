"""Teacher-facing submission pack (graded deliverables only; internal prep such as viva notes, panel Q&A rehearsal
and the investment-committee scorecard is left out).

Outputs in 06_Submission/:
  WeaveWorks_Group4_Final_Submission.pdf   cover + contents + 13 sections in the brief's order
  WeaveWorks_Group4_Supporting_Files.zip   working spreadsheets, editable decks, datasets, creatives, Agent files
  sections/                                 each section as its own PDF
Needs LibreOffice (soffice) and poppler (pdfinfo, pdfunite)."""
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

import facts
from docx_lib import Doc

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "06_Submission"
SECT = OUT / "sections"
FINAL = OUT / "WeaveWorks_Group4_Final_Submission.pdf"
ZIP = OUT / "WeaveWorks_Group4_Supporting_Files.zip"

SECTIONS = [
    ("00_Team_and_Project_Management/Team_Charter_and_Workplan.docx", "Team, roles, workplan, AI disclosure and requirement map", "Project"),
    ("01_Diagnose/Opportunity_Scan.docx", "Opportunity scan: value chain, 17 use cases, value x feasibility 2x2", "Phase 1 Diagnose"),
    ("02_Build/P1_Marketing/Marketing_Pack.docx", "P1 Marketing: segments, personas, campaign, Canva creatives, emails, ads", "Phase 2 Build"),
    ("02_Build/P2_Customer_Support_Agent/Agent_Build_Pack.docx", "P2 Customer support Agent (Gemini Gem) and test results", "Phase 2 Build"),
    ("02_Build/P3_Finance/Peer_Annual_Report_Summary.docx", "P3 Finance: peer annual-report summary, verification table, 3-scenario budget", "Phase 2 Build"),
    ("02_Build/P4_Operations/Operations_Pack.docx", "P4 Operations: demand forecast, DAX variance, supply-disruption decision", "Phase 2 Build"),
    ("02_Build/P5_Sales/B2B_Proposal_Deck_Nordlicht.pptx", "P5 Sales: B2B proposal deck for the largest segment", "Phase 2 Build"),
    ("02_Build/P5_Sales/Sales_Prompt_Log.docx", "P5 Sales: prompt log", "Phase 2 Build"),
    ("03_Stress_Test/Shock_E_Response_Competitor_Move.docx", "Shock E response: competitor AI personalisation and 10% price cut", "Phase 3 Stress-test"),
    ("04_Decide/Governance_Pack.docx", "Governance: AI acceptable-use policy, risk register, approval workflow, DPDP Act", "Phase 4 Decide"),
    ("04_Decide/Change_Plan_ADKAR.docx", "Change plan (ADKAR) for the merchandising team", "Phase 4 Decide"),
    ("04_Decide/Roadmap_18_Month.docx", "18-month roadmap, budget by horizon and ROI summary", "Phase 4 Decide"),
    ("05_Defend/Board_Pitch_Deck.pptx", "Board pitch deck", "Phase 5 Defend"),
]

SUPPORT = [
    ("04_Decide/ROI_Model.xlsx", "Models/ROI_Model.xlsx"),
    ("02_Build/P3_Finance/Finance_Budget_and_Peer.xlsx", "Models/Finance_Budget_and_Peer_Verification.xlsx"),
    ("02_Build/P4_Operations/Demand_Forecast_and_Supply_Decision.xlsx", "Models/Demand_Forecast_and_Supply_Decision.xlsx"),
    ("04_Decide/Risk_Register.xlsx", "Models/Risk_Register.xlsx"),
    ("02_Build/P2_Customer_Support_Agent/Agent_Test_Suite.xlsx", "Agent/Agent_Test_Suite_Results.xlsx"),
    ("02_Build/P2_Customer_Support_Agent/Agent_Instructions.md", "Agent/Agent_Instructions.md"),
    ("05_Defend/Board_Pitch_Deck.pptx", "Decks/Board_Pitch_Deck.pptx"),
    ("02_Build/P5_Sales/B2B_Proposal_Deck_Nordlicht.pptx", "Decks/B2B_Proposal_Deck.pptx"),
    ("02_Build/P1_Marketing/buyers_synthetic.csv", "Data/buyers_synthetic.csv"),
    ("02_Build/P1_Marketing/buyers_segmented.csv", "Data/buyers_segmented.csv"),
    ("02_Build/P4_Operations/DAX_Measures.md", "Data/powerbi/DAX_Measures.md"),
]
SUPPORT_DIRS = [
    ("02_Build/P2_Customer_Support_Agent/knowledge_base", "Agent/knowledge_base"),
    ("02_Build/P4_Operations/powerbi_data", "Data/powerbi"),
]
LINKS = [
    ("Canva creatives (3 editable designs)", "https://www.canva.com/folder/FAHbuaqQHOs"),
    ("Agent backup demo (same instructions and knowledge base)", "https://claude.ai/artifact/CNcLbDjCa2Smmh5xujpYaD"),
]


def run(cmd, **kw):
    return subprocess.run(cmd, check=True, capture_output=True, text=True, **kw)


def to_pdf(src, dst, tmp):
    run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, str(src)], env={"HOME": tmp, "PATH": "/usr/bin:/bin"})
    shutil.move(str(Path(tmp) / (Path(src).stem + ".pdf")), dst)


def pages(pdf):
    out = run(["pdfinfo", str(pdf)]).stdout
    return int(next(l for l in out.splitlines() if l.startswith("Pages")).split()[-1])


def cover(path, counts, cover_pages):
    d = Doc(f"AI Transformation Plan: {facts.CLIENT}",
            "AI Transformation Consultancy Challenge - Gen AI for Business - final submission",
            "All four members (CEO role shared)", "Submission")
    d.h2("Team")
    d.table(["Member", "Role", "Owns"], [(t["name"], t["role"], t["owns"]) for t in facts.TEAM], widths=[3.4, 5.6, 8.0], size=9)
    d.p(f"Brief: Rs 50 lakh and 18 months to adopt Gen AI. Shock card {facts.SHOCK_CARD}: {facts.SHOCK}", size=9.5)
    d.h2("Contents")
    rows, start = [], cover_pages + 1
    for i, ((src, title, phase), n) in enumerate(zip(SECTIONS, counts), 1):
        rows.append((str(i), phase, title, str(start)))
        start += n
    d.table(["#", "Phase", "Section", "PDF page"], rows, widths=[0.8, 3.2, 11.4, 1.6], size=8.5, align_right=(3,))
    d.h2("Supporting files and links")
    d.p("WeaveWorks_Group4_Supporting_Files.zip: the working Excel models (ROI, budget and peer verification, demand forecast, "
        "risk register), Agent test results, editable PowerPoint decks, synthetic datasets, Power BI data with DAX measures, "
        "and the Agent's instructions and knowledge base.", size=9.5)
    d.table(["Item", "Link"], LINKS, widths=[7.0, 10.0], size=9)
    d.p("All company data are fictional or synthetic unless cited; real-world facts are cited in each section. AI use is disclosed "
        "in the prompt logs of every prototype.", size=8.5, italic=True)
    d.save(path)


def build():
    if OUT.exists():
        shutil.rmtree(OUT)
    SECT.mkdir(parents=True)
    with tempfile.TemporaryDirectory() as tmp:
        sect_pdfs = []
        for i, (src, title, _) in enumerate(SECTIONS, 1):
            dst = SECT / f"{i:02d}_{Path(src).stem}.pdf"
            to_pdf(ROOT / src, dst, tmp)
            sect_pdfs.append(dst)
        counts = [pages(p) for p in sect_pdfs]
        cover_docx = Path(tmp) / "Cover_and_Contents.docx"
        cover_pdf = Path(tmp) / "Cover_and_Contents.pdf"
        guess = 1
        for _ in range(3):
            cover(cover_docx, counts, guess)
            to_pdf(cover_docx, cover_pdf, tmp)
            if pages(cover_pdf) == guess:
                break
            guess = pages(cover_pdf)
        run(["pdfunite", str(cover_pdf), *map(str, sect_pdfs), str(FINAL)])
    with zipfile.ZipFile(ZIP, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(FINAL, FINAL.name)
        for src, arc in SUPPORT:
            z.write(ROOT / src, arc)
        for src, arc in SUPPORT_DIRS:
            for f in sorted((ROOT / src).iterdir()):
                z.write(f, f"{arc}/{f.name}")
        for f in sorted((ROOT / "02_Build/P1_Marketing/creatives").glob("*.png")):
            z.write(f, f"Creatives/{f.name}")
    print(FINAL.name, pages(FINAL), "pages")
    print(ZIP.name, f"{ZIP.stat().st_size / 1e6:.1f} MB")


if __name__ == "__main__":
    build()
