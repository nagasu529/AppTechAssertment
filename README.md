# AppTechAssertment — Local AI Multi-Agent Impact Pathway & CBA Assessment System

A privacy-preserving, **100% local AI multi-agent system** for auditing research **Impact Pathways** and **Cost-Benefit Analysis (CBA)** across funded applied-technology project portfolios (designed for PMUA / บพท. Base Year 2568 evaluation workflows).

## Key Features

- **Local LLM Multi-Agent Crew (`audit_crew.py`)**: Built with **CrewAI** running on a local **Ollama** model (`ollama/qwen2.5`, `http://localhost:11434`) so sensitive project proposals and financial spreadsheets never leave the local machine.
- **Deterministic Python CBA Engine (`cba_engine.py`)**: Automatically selects the most complete `.xlsx` CBA workbook per project, verifies financial formulas (NPV, BCR, IRR, discount rate 5%, Ex-Post / Ex-Ante horizons), and generates structured Markdown audit tables for the LLM agents.
- **Multi-Format Document Extraction (`extractors.py`)**: Reads `.pptx` (Impact Pathway slides), `.xlsx` (CBA sheets), `.docx`, and `.pdf` files from structured project folders.
- **Single Source of Truth Rubric (`impact_pathway_cba_2568.md`)**: Centralized evaluation criteria for AppTech, Upscale, and Technology Transfer Center project groups.
- **Batch Processing & Portfolio Analytics (`run_batch.py`, `summarize_portfolio.py`, `doc/scripts/`)**: Runs batch audits across ~80 projects and generates portfolio-level summaries, quality sanity checks, tables, and figures.

## Repository Structure

```text
AppTechAssertment/
├── audit_crew.py              # CrewAI 3-agent local LLM workflow (Ollama qwen2.5)
├── cba_engine.py              # Deterministic Python CBA calculator & scorer
├── extractors.py              # PPTX / XLSX / DOCX / PDF document loaders
├── run_batch.py               # Batch runner across multi-group project folders
├── summarize_portfolio.py     # Portfolio-level aggregation & risk-tiering
├── impact_pathway_cba_2568.md # Standardized Impact Pathway & CBA audit rubric
└── doc/
    ├── coaching/              # Coaching design & JSON brief schema
    └── scripts/               # Table, figure, sanity-check & DOCX export scripts
```

> **Privacy Note:** Raw grantee files (`data/`) and individual project audit outputs (`doc/data/`, `doc/build/`, `doc/tables/`, `doc/sections/`, `doc/figures/`) are intentionally excluded via `.gitignore`.

## Requirements

- Python 3.10+
- [Ollama](https://ollama.com/) running locally with `qwen2.5` (`ollama pull qwen2.5`)
- Python packages: `crewai`, `openpyxl`, `python-pptx`, `python-docx`, `pypdf` (or equivalent extractors)

## Usage

1. Start Ollama locally (`ollama serve`) and ensure `qwen2.5` is available.
2. Place project folders under `data/raw/<Group>/<ProjectName>/` containing `.pptx` and `.xlsx` files.
3. Run batch auditing:
   ```bash
   python3 run_batch.py
   python3 summarize_portfolio.py
   ```
