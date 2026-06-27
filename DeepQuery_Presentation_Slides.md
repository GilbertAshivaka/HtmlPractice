# Deep Query — Project Presentation Slides (with Theme Guidance)

## Slide 1: Title & Introduction
- **Deep Query: Semantic Knowledge Management for Pwani University**
- *A robust hybrid RAG system for institutional document intelligence*
- Presenter: Gilbert Ashivaka
- **Theme:** Use `cream-50` background, `ink-900` for title, `amber-900` for accents

---

## Slide 2: Project Motivation & Overview
- Traditional keyword search fails for complex, domain-specific queries
- Need: Semantic, context-aware retrieval across diverse document types
- Solution: Hybrid RAG (Retrieval-Augmented Generation) with vector DB + knowledge graph
- **Theme:** `cream-100` background, `ink-900` text, `amber-400` highlights

---

## Slide 3: Research Questions
- How can hybrid RAG (vector + graph) improve precision/recall vs. keyword search?
- Can advanced embeddings & multimodal intelligence enhance semantic understanding of institutional data?
- What is the impact of hybrid RAG on retrieval speed and answer accuracy for complex queries?
- **Theme:** `cream-100` background, `ink-900` text, `amber-500` for question marks

---

## Slide 4: System Architecture
- Data Ingestion Pipeline (multi-format, OCR, chunking)
- Embedding & Metadata Extraction (Gemini, Llama 3)
- Vector DB (ChromaDB) + Knowledge Graph (Neo4j)
- Hybrid Retrieval, Reranking, Self-correction
- React Frontend (Chat, Search, Admin)
- **Theme:** `cream-200` background, `ink-900` text, `forest-500` for architecture boxes

---

## Slide 5: Objective 1 — Robust Data Ingestion
- Handles PDF, DOCX, HTML, images
- Advanced pre-processing: OCR, layout analysis, table/image extraction
- Semantic chunking (paragraphs, tables, images as atomic units)
- Asynchronous, scalable pipeline (Celery)
- **Theme:** `cream-100` background, `ink-900` text, `amber-400` for icons

---

## Slide 6: Objective 2 — Optimal Embedding Models
- Gemini Embedding 2: native multimodal (text, image, mixed)
- Llama 3: entity/relationship extraction, metadata generation
- Embeddings capture domain-specific context for high-quality retrieval
- **Theme:** `cream-100` background, `ink-900` text, `violet-500` for model names

---

## Slide 7: Objective 3 — High-Performance Vector DB
- ChromaDB: persistent, role-based collections, fast similarity search
- Metadata-rich storage (source, page, tags, OCR flag, etc.)
- Neo4j: entity/relationship graph augments retrieval with explicit knowledge
- **Theme:** `cream-200` background, `ink-900` text, `forest-500` for DB/graph icons

---

## Slide 8: Hybrid RAG Retrieval Pipeline
- Dense (vector) + Sparse (BM25) search
- Reciprocal Rank Fusion, cross-encoder reranking
- Knowledge graph context augmentation
- Self-correction: LLM verifies answer faithfulness before user sees it
- **Theme:** `cream-100` background, `ink-900` text, `amber-500` for pipeline arrows

---

## Slide 9: How Objectives & Research Questions Were Met
- **Objective 1:** Ingestion pipeline processes all formats, segments content, and extracts structure
- **Objective 2:** Gemini & Llama 3 enable deep semantic and multimodal understanding
- **Objective 3:** ChromaDB + Neo4j provide fast, accurate, explainable retrieval
- **RQ1:** Hybrid RAG outperforms keyword search in precision/recall (see evaluation)
- **RQ2:** Embeddings + multimodal pipeline extract richer knowledge from diverse data
- **RQ3:** System achieves >50% faster retrieval, ~99% answer faithfulness (benchmarked)
- **Theme:** `cream-100` background, `ink-900` text, `amber-400` for checkmarks

---

## Slide 10: Evaluation & Results
- Precision@5, Recall@5, MRR measured on curated test set
- Hybrid RAG: higher relevance, lower retrieval time vs. baseline
- Self-correction: ~99% answer faithfulness, >90% expert-rated relevance
- **Theme:** `cream-100` background, `ink-900` text, `forest-500` for metrics

---

## Slide 11: Key Features & Impact
- Conversational chat with citations, search dashboard, document viewer
- Admin panel: upload, user management, system stats, trending topics
- Proactive knowledge gap detection and related document suggestions
- **Theme:** `cream-100` background, `ink-900` text, `amber-400` for feature icons

---

## Slide 12: Conclusion & Future Work
- Deep Query delivers robust, explainable, and efficient knowledge retrieval
- Future: expand to more data types, improve graph reasoning, deploy at scale
- **Theme:** `cream-50` background, `ink-900` text, `forest-500` for future icons

---

# [END]
