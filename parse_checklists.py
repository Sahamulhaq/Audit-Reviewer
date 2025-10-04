import os
import json
from docx import Document

def parse_checklist(docx_path, json_path, system_type):
    """Parse ISO checklist docx into structured JSON by reading tables."""
    doc = Document(docx_path)
    checklist = []
    current_clause = None
    current_category = None

    # Question prefixes to identify requirement rows
    question_prefixes = ["Have you", "Do you", "Can your", "Has ", "Is there", "Are there", "Does the", "Did you"]

    for table in doc.tables:
        for i, row in enumerate(table.rows):
            # Check if we have at least one cell
            if len(row.cells) == 0:
                continue
                
            # Get the text of the first cell
            first_cell_text = row.cells[0].text.strip()
            
            # Skip empty rows
            if not first_cell_text:
                continue
                
            # Check if this is a clause header (e.g., "Clause 4 Context of the organisation")
            if first_cell_text.startswith("Clause"):
                parts = first_cell_text.split(" ", 2)  # Split into max 3 parts
                if len(parts) >= 3:
                    current_clause = parts[1]
                    current_category = parts[2]
                else:
                    # If there's no category, just take the clause number
                    current_clause = parts[1] if len(parts) >= 2 else ""
                    current_category = ""
                continue
                
            # Check if this is a requirement/question
            if any(first_cell_text.startswith(prefix) for prefix in question_prefixes):
                requirement_text = first_cell_text
                checklist.append({
                    "clause": current_clause,
                    "requirement": requirement_text,
                    "category": current_category,
                    "system": system_type
                })

    os.makedirs(os.path.dirname(json_path), exist_ok=True)

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(checklist, f, indent=2, ensure_ascii=False)

    print(f"✅ Saved {json_path} with {len(checklist)} entries")

if __name__ == "__main__":
    base = os.path.dirname(__file__)
    docs = os.path.join(base, "docs")
    out = os.path.join(base, "checklists")

    files = [
        ("ATLAS Certification Checklist 9001-2015 (25).docx", "checklist_9001.json", "QMS"),
        ("ATLAS Certification Checklist 14001-2015 (25).docx", "checklist_14001.json", "EMS"),
        ("ATLAS Certification Checklist 45001-2018 (25).docx", "checklist_45001.json", "OHSMS")
    ]

    for docx_name, json_name, sys_type in files:
        docx_path = os.path.join(docs, docx_name)
        json_path = os.path.join(out, json_name)

        if os.path.exists(docx_path):
            parse_checklist(docx_path, json_path, sys_type)
        else:
            print(f"⚠️ Missing: {docx_path}")
