# Agentic PPT Generator

An AI-assisted PowerPoint generation application that creates downloadable, editable PowerPoint presentations from user-provided topics.

## Features

- Generate PowerPoint presentations from a topic.
- Support multiple presentation types:
  - Educational
  - Business
  - Technology
  - Research
  - Startup Pitch
- Automatic template/layout selection based on presentation content.
- Multiple presentation themes.
- 35+ named layout styles.
- Editable PowerPoint text, shapes, tables, and other supported elements.
- Download generated `.pptx` files.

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
│   └── venv/
├── frontend/
│   └── app/
│       └── page.tsx
├── generated/
├── .env.example
└── .gitignore
```

## Getting Started

### Prerequisites

- Python 3.11+
- Node.js and npm
- Git

### 1. Clone the repository

```bash
git clone https://github.com/sampath9955/Agentic_PPT_Generator.git
cd Agentic_PPT_Generator
```

### 2. Start the backend

```powershell
cd backend
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install fastapi uvicorn python-pptx
python -m uvicorn app.main:app --reload --host 127.0.0.1 --port 8000
```

Backend documentation: http://127.0.0.1:8000/docs

### 3. Start the frontend

Open another terminal:

```powershell
cd frontend
npm install
npm run dev
```

Open http://localhost:3000

## API Endpoints

| Method | Endpoint | Description |
|---|---|---|
| GET | `/` | API home |
| GET | `/health` | Health check |
| POST | `/generate` | Generate a presentation |
| GET | `/download/{file_id}` | Download a presentation |

## Current Implementation

The current version uses predefined PowerPoint layout styles and content-based selection logic. It generates editable PowerPoint elements using Python.

Full LLM-powered reasoning and AI integration can be added as future enhancements.

## Future Improvements

- LLM-powered presentation planning.
- More advanced layout intelligence.
- AI-generated images and illustrations.
- Additional presentation themes.
- Improved slide design and visual consistency.
- Cloud deployment.

## Project Status

Actively under development.

## Author

**Sampath**

GitHub: https://github.com/sampath9955

---

If you find this project useful, consider giving the repository a star!
