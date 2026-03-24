"""
Apollo Prospector — Automated contact enrichment for Erudition Systems BD
Usage: python apollo_prospector.py --api-key YOUR_APOLLO_API_KEY
"""

import argparse
import json
import time
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ── Config ──────────────────────────────────────────────────────────────────

FIRMS = [
    "Jump Trading",
    "Hudson River Trading",
    "Citadel Securities",
    "Jane Street",
    "Tower Research Capital",
    "Virtu Financial",
    "XTX Markets",
    "Optiver",
    "IMC Financial Markets",
    "DRW Trading",
    "Flow Traders",
    "Susquehanna International Group",
    "Akuna Capital",
    "QuantLab",
    "Five Rings Capital",
    "Headlands Technologies",
    "G-Research",
    "Maven Securities",
    "Squarepoint Capital",
    "Vatic Investments",
    "Radix Trading",
    "Tradebot Systems",
    "GTS",
    "Voleon Group",
    "TGS Management",
    "Aquatic Capital",
    "Volant Trading",
    "Spire-X",
    "Old Mission Capital",
]

# Apollo title keywords to target the right roles
TITLE_KEYWORDS = [
    "Software Engineer",
    "Infrastructure Engineer",
    "Platform Engineer",
    "Quantitative Developer",
    "Systems Engineer",
    "Backend Engineer",
    "Site Reliability",
    "DevOps",
    "CTO",
    "VP Engineering",
    "Head of Engineering",
    "Head of Infrastructure",
    "Head of Technology",
    "Engineering Manager",
    "Tech Lead",
    "Trading Systems",
    "Low Latency",
]

# Seniority levels (exclude interns/entry)
SENIORITY_LEVELS = ["senior", "manager", "director", "vp", "c_suite", "owner", "partner"]

MAX_CONTACTS_PER_FIRM = 10  # Adjust based on your Apollo plan credits
RATE_LIMIT_DELAY = 1.5      # Seconds between API calls to avoid rate limits


# ── Apollo API ──────────────────────────────────────────────────────────────

def search_people(api_key: str, company_name: str) -> list[dict]:
    """Search Apollo for people at a given company matching our target roles."""
    url = "https://api.apollo.io/api/v1/mixed_people/search"

    headers = {
        "Content-Type": "application/json",
        "Cache-Control": "no-cache",
    }

    payload = {
        "api_key": api_key,
        "q_organization_name": company_name,
        "person_titles": TITLE_KEYWORDS,
        "person_seniorities": SENIORITY_LEVELS,
        "page": 1,
        "per_page": MAX_CONTACTS_PER_FIRM,
    }

    try:
        resp = requests.post(url, json=payload, headers=headers, timeout=30)
        resp.raise_for_status()
        data = resp.json()
        return data.get("people", [])
    except requests.exceptions.RequestException as e:
        print(f"  ⚠ API error for {company_name}: {e}")
        return []


def enrich_email(api_key: str, person_id: str) -> dict:
    """Attempt to enrich a person's email via Apollo (costs 1 credit)."""
    url = "https://api.apollo.io/api/v1/people/match"

    payload = {
        "api_key": api_key,
        "id": person_id,
        "reveal_personal_emails": False,
        "reveal_phone_number": True,
    }

    try:
        resp = requests.post(url, json=payload, timeout=30)
        resp.raise_for_status()
        person = resp.json().get("person", {})
        return {
            "email": person.get("email", ""),
            "phone": (person.get("phone_numbers") or [{}])[0].get("sanitized_number", ""),
        }
    except requests.exceptions.RequestException:
        return {"email": "", "phone": ""}


# ── Excel Output ────────────────────────────────────────────────────────────

def build_excel(contacts: list[dict], output_path: str):
    """Write contacts to a formatted Excel workbook."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Prospects"

    headers = [
        "Name",
        "Title",
        "Company",
        "LinkedIn URL",
        "Email",
        "Phone",
        "Seniority",
        "City",
        "About / Notes",
    ]

    # Header styling
    header_font = Font(bold=True, color="FFFFFF", size=11, name="Arial")
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        bottom=Side(style="thin", color="CCCCCC"),
    )

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # Data rows
    body_font = Font(size=10, name="Arial")
    link_font = Font(size=10, name="Arial", color="0563C1", underline="single")

    for i, c in enumerate(contacts, 2):
        ws.cell(row=i, column=1, value=c.get("name", "")).font = body_font
        ws.cell(row=i, column=2, value=c.get("title", "")).font = body_font
        ws.cell(row=i, column=3, value=c.get("company", "")).font = body_font

        linkedin = c.get("linkedin_url", "")
        link_cell = ws.cell(row=i, column=4, value=linkedin)
        if linkedin:
            link_cell.hyperlink = linkedin
            link_cell.font = link_font
        else:
            link_cell.font = body_font

        ws.cell(row=i, column=5, value=c.get("email", "")).font = body_font
        ws.cell(row=i, column=6, value=c.get("phone", "")).font = body_font
        ws.cell(row=i, column=7, value=c.get("seniority", "")).font = body_font
        ws.cell(row=i, column=8, value=c.get("city", "")).font = body_font
        ws.cell(row=i, column=9, value=c.get("headline", "")).font = body_font

        for col in range(1, len(headers) + 1):
            ws.cell(row=i, column=col).border = thin_border

    # Column widths
    widths = [22, 32, 24, 40, 30, 18, 14, 18, 50]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + col) if col <= 26 else ""].width = w
    # Fix column letters for all columns
    for idx, w in enumerate(widths):
        col_letter = chr(65 + idx)
        ws.column_dimensions[col_letter].width = w

    # Freeze top row
    ws.freeze_panes = "A2"

    # Auto-filter
    ws.auto_filter.ref = f"A1:I{len(contacts) + 1}"

    wb.save(output_path)
    print(f"\n✅ Saved {len(contacts)} contacts to {output_path}")


# ── Main ────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Apollo Prospector for Erudition Systems")
    parser.add_argument("--api-key", required=True, help="Your Apollo API key")
    parser.add_argument("--output", default="erudition_prospects.xlsx", help="Output Excel path")
    parser.add_argument("--enrich", action="store_true", help="Also enrich emails/phones (costs credits)")
    parser.add_argument("--max-per-firm", type=int, default=10, help="Max contacts per firm")
    args = parser.parse_args()

    global MAX_CONTACTS_PER_FIRM
    MAX_CONTACTS_PER_FIRM = args.max_per_firm

    all_contacts = []

    print(f"🔍 Searching {len(FIRMS)} firms for target roles...\n")

    for i, firm in enumerate(FIRMS, 1):
        print(f"[{i}/{len(FIRMS)}] {firm}...", end=" ")
        people = search_people(args.api_key, firm)
        print(f"found {len(people)} matches")

        for p in people:
            contact = {
                "name": p.get("name", ""),
                "title": p.get("title", ""),
                "company": firm,
                "linkedin_url": p.get("linkedin_url", ""),
                "email": p.get("email", ""),
                "phone": "",
                "seniority": p.get("seniority", ""),
                "city": p.get("city", ""),
                "headline": p.get("headline", ""),
            }

            # Optional: enrich for email + phone (costs 1 credit per person)
            if args.enrich and p.get("id"):
                enriched = enrich_email(args.api_key, p["id"])
                contact["email"] = enriched.get("email", contact["email"])
                contact["phone"] = enriched.get("phone", "")
                time.sleep(0.5)  # Sub-rate-limit for enrichment calls

            all_contacts.append(contact)

        time.sleep(RATE_LIMIT_DELAY)

    build_excel(all_contacts, args.output)

    # Summary
    print(f"\n📊 Summary:")
    print(f"   Firms searched: {len(FIRMS)}")
    print(f"   Total contacts: {len(all_contacts)}")
    print(f"   With email:     {sum(1 for c in all_contacts if c['email'])}")
    print(f"   With LinkedIn:  {sum(1 for c in all_contacts if c['linkedin_url'])}")


if __name__ == "__main__":
    main()