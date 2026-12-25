# Agentic PPT Generator

A web application for creating downloadable, editable PowerPoint presentations from a user-provided topic. The current version uses predefined slide content and rule-based layout selection; it does not yet generate AI research or LLM-written content.

## Features

- Generate PowerPoint files (`.pptx`) from a topic.
- Support Educational, Business, Technology, Research, and Startup Pitch presentation types.
- Select layouts automatically using topic keywords and presentation type.
- Choose from five design themes: Professional, Modern, Minimal, Academic, and Creative.
- Includes 38 named layout styles built from a smaller set of reusable rendering families.
- Create editable PowerPoint text, shapes, tables, and charts where supported.
- Download generated presentations.

> **Current limitation:** This is a demo-content generator. Slide text is created from predefined templates, not AI-generated research. LLM-powered planning and content generation are future enhancements.

## Technology Stack

**Frontend**
- Next.js
- React
- TypeScript
- Tailwind CSS

**Backend**
- Python
- FastAPI
- python-pptx

## Project Structure

```text
Agentic_PPT_Generator/
├── backend/
│   ├── app/
│   │   ├── main.py
│   │   └── ppt_generator.py
│   └── requirements.txt
├── frontend/
│   ├── app/
│   │   └── page.tsx
│   └── package.json
├── generated/          # Generated presentations (not committed)
├── .env.example
├── .gitignore
└── README.md
```

The Python virtual environment (`backend/venv/`) and frontend dependencies (`frontend/node_modules/`) are created locally during setup and are not part of the repository.

## Getting Started

### Prerequisites

- Python 3.11+
- Node.js and npm
- Git

### 1. Clone the repository

```powershell
git clone https://github.com/sampath9955/Agentic_PPT_Generator.git
cd Agentic_PPT_Generator
```

### 2. Start the backend

In PowerShell:

```powershell
cd backend
python -m venv venv
.\venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m uvicorn app.main:app --reload --host 127.0.0.1 --port 8000
```

Keep this terminal open while using the application.

- API: http://127.0.0.1:8000/
- Health check: http://127.0.0.1:8000/health
- Interactive API documentation: http://127.0.0.1:8000/docs

### 3. Start the frontend

Open a **second terminal** at the repository root:

```powershell
cd frontend
npm install
npm run dev
```

Open http://localhost:3000 in your browser.

## API Endpoints

| Method | Endpoint | Description |
|---|---|---|
| GET | `/` | API home |
| GET | `/health` | Backend health check |
| POST | `/generate` | Generate a presentation |
| GET | `/download/{file_id}` | Download a generated presentation |

## Current Implementation and Limitations

- Presentation content is generated from predefined demo text based on the selected presentation type.
- Layout selection uses topic keywords and presentation type rules; it is not LLM-based reasoning.
- The 38 named layout styles reuse a smaller set of rendering families, so they are not all completely unique slide renderers.
- PowerPoint text, shapes, tables, and supported charts are editable.
- Chart values and other example data may be illustrative rather than researched facts. Verify generated content before presenting it.

## Planned Improvements

- LLM-powered presentation planning and content generation.
- Research with reliable sources and citations.
- More distinct layout renderers and improved layout intelligence.
- AI-generated images and illustrations.
- More themes and improved visual consistency.
- Configurable API URLs and cloud deployment.

## Project Status

Actively under development. The current local development setup is intended for testing, not production deployment.

## Author

**Sampath**

GitHub: https://github.com/sampath9955

---

If you find this project useful, consider giving the repository a star!
