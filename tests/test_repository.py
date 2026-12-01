from __future__ import annotations

import importlib.util
import re
from pathlib import Path

import yaml
from docx import Document
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SKILL_DIR = ROOT / "skills" / "business" / "master-execution-blueprint"
SKILL = SKILL_DIR / "SKILL.md"
EXAMPLE = ROOT / "examples" / "fieldnote-studio"


def load_example_module():
    spec = importlib.util.spec_from_file_location("fieldnote_example", EXAMPLE / "build_example.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def test_skill_frontmatter_and_links():
    text = SKILL.read_text(encoding="utf-8")
    assert text.startswith("---\n")
    match = re.match(r"^---\n(.*?)\n---\n(.*)$", text, flags=re.S)
    assert match
    frontmatter = yaml.safe_load(match.group(1))
    assert frontmatter["name"] == "master-execution-blueprint"
    assert frontmatter["version"] == "0.1.1"
    assert len(frontmatter["description"]) <= 60
    assert frontmatter["description"].endswith(".")
    assert match.group(2).strip()
    links = set(re.findall(r"`((?:references|templates)/[^`]+)`", text))
    assert links == {
        "references/content-and-evidence.md",
        "references/editorial-word.md",
        "references/financial-model.md",
        "templates/blueprint-brief.md",
    }
    assert all((SKILL_DIR / link).is_file() for link in links)


def test_financial_scenarios_reconcile():
    module = load_example_module()
    for result in module.RESULTS.values():
        assert result["ending_cash"] == module.OPENING_CASH + result["net_cash_flow"]
        assert result["founder_deferred"] == result["founder_expense"] - result["founder_cash"]
        assert result["contribution"] == result["revenue"] - result["direct_cost"]
    base = module.RESULTS["Base"]
    assert base["projects"] == 28
    assert base["revenue"] == 98_000
    assert base["operating_profit"] == 9_500
    assert base["ending_cash"] == 58_500


def test_generated_workbook_structure():
    workbook = load_workbook(EXAMPLE / "fieldnote-financial-model.xlsx", data_only=False)
    assert workbook.sheetnames == ["Summary", "Assumptions", "Downside", "Base", "Upside"]
    assert workbook["Base"]["D2"].value == "=B2*C2"
    assert workbook["Base"]["R13"].value == "=Q13+P13"
    assert workbook["Summary"]["I3"].value == "='Base'!R14"


def test_generated_docx_structure():
    document = Document(EXAMPLE / "fieldnote-execution-blueprint.docx")
    headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
    for title in [
        "Executive Decision Summary",
        "Purpose & Strategic Thesis",
        "Market Evidence & Offer",
        "Go-to-Market System",
        "Operating Model & Governance",
        "Financial Model & Cash",
        "Roadmap, Risks & Decision Triggers",
        "Assumption & Evidence Register",
    ]:
        assert title in headings
    assert len(document.tables) >= 20


def test_annual_unit_price_and_profit_to_cash_bridge():
    workbook = load_workbook(EXAMPLE / "fieldnote-financial-model.xlsx")
    model = load_example_module()
    for name, result in model.RESULTS.items():
        assert workbook[name]["C14"].value == "=IF(B14=0,0,D14/B14)"
        assert result["net_cash_flow"] == result["operating_profit"] + result["founder_deferred"]
