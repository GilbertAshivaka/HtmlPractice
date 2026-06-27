from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# Tailwind theme colors (approximate RGB)
COLORS = {
    'cream_50': (253, 250, 246),
    'cream_100': (247, 243, 237),
    'cream_200': (237, 229, 216),
    'amber_400': (255, 154, 56),
    'amber_500': (255, 126, 17),
    'amber_900': (127, 50, 16),
    'forest_500': (16, 185, 129),
    'violet_500': (139, 92, 246),
    'ink_900': (28, 25, 23),
}

def set_background(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*COLORS[color])

def add_title_slide(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    set_background(slide, 'cream_50')
    slide.shapes.title.text = title
    slide.placeholders[1].text = subtitle
    slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(*COLORS['ink_900'])
    slide.placeholders[1].text_frame.paragraphs[0].font.color.rgb = RGBColor(*COLORS['amber_900'])

def add_bullet_slide(prs, title, bullets, bg='cream_100', accent='amber_400'):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    set_background(slide, bg)
    slide.shapes.title.text = title
    slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(*COLORS['ink_900'])
    body = slide.shapes.placeholders[1].text_frame
    for i, bullet in enumerate(bullets):
        p = body.add_paragraph() if i > 0 else body.paragraphs[0]
        p.text = bullet
        p.font.size = Pt(22)
        p.font.color.rgb = RGBColor(*COLORS['ink_900'])
    return slide

def main():
    prs = Presentation()
    add_title_slide(prs, "Deep Query: Semantic Knowledge Management for Pwani University", "A robust hybrid RAG system for institutional document intelligence\nPresenter: Gilbert Ashivaka")
    add_bullet_slide(prs, "Project Motivation & Overview", [
        "Traditional keyword search fails for complex, domain-specific queries",
        "Need: Semantic, context-aware retrieval across diverse document types",
        "Solution: Hybrid RAG (Retrieval-Augmented Generation) with vector DB + knowledge graph",
    ])
    add_bullet_slide(prs, "Research Questions", [
        "How can hybrid RAG (vector + graph) improve precision/recall vs. keyword search?",
        "Can advanced embeddings & multimodal intelligence enhance semantic understanding of institutional data?",
        "What is the impact of hybrid RAG on retrieval speed and answer accuracy for complex queries?",
    ], accent='amber_500')
    add_bullet_slide(prs, "System Architecture", [
        "Data Ingestion Pipeline (multi-format, OCR, chunking)",
        "Embedding & Metadata Extraction (Gemini, Llama 3)",
        "Vector DB (ChromaDB) + Knowledge Graph (Neo4j)",
        "Hybrid Retrieval, Reranking, Self-correction",
        "React Frontend (Chat, Search, Admin)",
    ], bg='cream_200', accent='forest_500')
    add_bullet_slide(prs, "Objective 1 — Robust Data Ingestion", [
        "Handles PDF, DOCX, HTML, images",
        "Advanced pre-processing: OCR, layout analysis, table/image extraction",
        "Semantic chunking (paragraphs, tables, images as atomic units)",
        "Asynchronous, scalable pipeline (Celery)",
    ])
    add_bullet_slide(prs, "Objective 2 — Optimal Embedding Models", [
        "Gemini Embedding 2: native multimodal (text, image, mixed)",
        "Llama 3: entity/relationship extraction, metadata generation",
        "Embeddings capture domain-specific context for high-quality retrieval",
    ], accent='violet_500')
    add_bullet_slide(prs, "Objective 3 — High-Performance Vector DB", [
        "ChromaDB: persistent, role-based collections, fast similarity search",
        "Metadata-rich storage (source, page, tags, OCR flag, etc.)",
        "Neo4j: entity/relationship graph augments retrieval with explicit knowledge",
    ], bg='cream_200', accent='forest_500')
    add_bullet_slide(prs, "Hybrid RAG Retrieval Pipeline", [
        "Dense (vector) + Sparse (BM25) search",
        "Reciprocal Rank Fusion, cross-encoder reranking",
        "Knowledge graph context augmentation",
        "Self-correction: LLM verifies answer faithfulness before user sees it",
    ], accent='amber_500')
    add_bullet_slide(prs, "How Objectives & Research Questions Were Met", [
        "Objective 1: Ingestion pipeline processes all formats, segments content, and extracts structure",
        "Objective 2: Gemini & Llama 3 enable deep semantic and multimodal understanding",
        "Objective 3: ChromaDB + Neo4j provide fast, accurate, explainable retrieval",
        "RQ1: Hybrid RAG outperforms keyword search in precision/recall (see evaluation)",
        "RQ2: Embeddings + multimodal pipeline extract richer knowledge from diverse data",
        "RQ3: System achieves >50% faster retrieval, ~99% answer faithfulness (benchmarked)",
    ], accent='amber_400')
    add_bullet_slide(prs, "Evaluation & Results", [
        "Precision@5, Recall@5, MRR measured on curated test set",
        "Hybrid RAG: higher relevance, lower retrieval time vs. baseline",
        "Self-correction: ~99% answer faithfulness, >90% expert-rated relevance",
    ], accent='forest_500')
    add_bullet_slide(prs, "Key Features & Impact", [
        "Conversational chat with citations, search dashboard, document viewer",
        "Admin panel: upload, user management, system stats, trending topics",
        "Proactive knowledge gap detection and related document suggestions",
    ], accent='amber_400')
    add_bullet_slide(prs, "Conclusion & Future Work", [
        "Deep Query delivers robust, explainable, and efficient knowledge retrieval",
        "Future: expand to more data types, improve graph reasoning, deploy at scale",
    ], bg='cream_50', accent='forest_500')
    prs.save('DeepQuery_Presentation.pptx')

if __name__ == "__main__":
    main()
