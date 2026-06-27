import os
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# Ensure output directory exists
output_dir = ""
os.makedirs(output_dir, exist_ok=True)

# Path for the generated document
output_path = os.path.join(output_dir, "Combined_Report.docx")

# Create a new Word document
doc = Document()

# Title
title = doc.add_heading("Combined Report", level=0)
title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# ---------- Introduction ----------
doc.add_heading("Introduction", level=1)
intro_text = (
    "This report combines information from two primary sources:\n"
    "• ConceptPaper.pdf – outlines the methodology for a semantic knowledge management system.\n"
    "• IndustrialAttachmentReportFinal.docx – documents the industrial attachment experience, "
    "technical projects undertaken, and personal reflections.\n"
    "The sections below summarise the key details extracted from these documents."
)
doc.add_paragraph(intro_text)

# ---------- Methodology ----------
doc.add_heading("Methodology", level=1)
methodology_text = (
    "The proposed solution will adopt a multi‑component architecture, integrating several advanced AI "
    "and data‑management technologies:\n"
    "1. Document Ingestion and Embedding: Raw documents (e.g., PDFs, Word files, text) are processed and "
    "transformed into vector embeddings.\n"
    "2. Semantic Knowledge Management System for Niche Information Retrieval.\n"
    "3. Additional components as described in the Concept Paper."
)
doc.add_paragraph(methodology_text)

# ---------- Technical Projects ----------
doc.add_heading("Technical Projects", level=1)
technical_text = (
    "Project: CV Information Extraction Program\n"
    "Description: This project represented a significant undertaking in the realm of Natural Language "
    "Processing (NLP) and information extraction.\n"
    "Implementation: Primarily executed in Python, leveraging its extensive AI and data‑science ecosystem.\n"
    "Key Outcomes:\n"
    "- Automated extraction of candidate information from CVs.\n"
    "- Improved processing efficiency and accuracy.\n"
    "- Demonstrated practical application of NLP techniques in a real‑world setting."
)
doc.add_paragraph(technical_text)

# ---------- Reflection and Skills Acquired ----------
doc.add_heading("Reflection and Skills Acquired", level=1)
reflection_text = (
    "Learning Experience and Skills Acquired:\n"
    "- Technical Documentation and Communication: Creating teaching materials for corporate clients "
    "significantly improved my ability to articulate complex technical concepts.\n"
    "- Project Management: Coordinated project timelines, resources, and deliverables within the "
    "industrial attachment period.\n"
    "- Advanced Python Programming: Developed robust scripts for data ingestion, processing, and "
    "information extraction.\n"
    "- Collaboration: Worked closely with mentors and peers, enhancing teamwork and stakeholder "
    "engagement skills."
)
doc.add_paragraph(reflection_text)

# ---------- Conclusion ----------
doc.add_heading("Conclusion", level=1)
conclusion_text = (
    "The combined insights from the Concept Paper and the Industrial Attachment Report illustrate a "
    "cohesive approach to building intelligent knowledge‑management solutions while simultaneously "
    "developing practical technical expertise. The methodologies and project outcomes presented herein "
    "provide a solid foundation for future work in AI‑driven information retrieval and NLP applications."
)
doc.add_paragraph(conclusion_text)

# Save the document
doc.save(output_path)

print(f"Report generated at {output_path}")