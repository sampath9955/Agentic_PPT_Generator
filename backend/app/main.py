
from pathlib import Path
from uuid import UUID, uuid4

from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel, Field

from app.ppt_generator import generate_presentation


PROJECT_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_DIR = PROJECT_ROOT / "generated"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


app = FastAPI(
    title="Agentic PPT Generator API",
    description="Create downloadable PowerPoint presentations",
    version="0.2.0",
)


app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:3000"],
    allow_credentials=False,
    allow_methods=["GET", "POST"],
    allow_headers=["Content-Type"],
)


class PresentationRequest(BaseModel):
    topic: str = Field(min_length=3, max_length=300)
    slides: int = Field(default=10, ge=5, le=20)
    presentation_type: str = Field(default="Educational", max_length=50)
    theme: str = Field(default="Professional", max_length=50)


@app.get("/")
def home():
    return {
        "message": "Agentic PPT Generator API is running",
        "version": "0.2.0",
    }


@app.get("/health")
def health_check():
    return {
        "status": "healthy",
        "service": "backend",
    }


@app.post("/generate")
def generate(request: PresentationRequest):
    file_id = str(uuid4())
    output_path = OUTPUT_DIR / f"{file_id}.pptx"

    try:
        generate_presentation(
            topic=request.topic,
            slide_count=request.slides,
            presentation_type=request.presentation_type,
            theme=request.theme,
            output_path=output_path,
        )

        return {
            "message": "PowerPoint created successfully",
            "file_id": file_id,
            "download_url": f"/download/{file_id}",
            "mode": "demo",
            "note": "This version uses demo slide content, not AI-generated research.",
        }

    except Exception as exc:
        if output_path.exists():
            output_path.unlink()

        print(f"PowerPoint generation error: {exc}")

        raise HTTPException(
            status_code=500,
            detail="PowerPoint generation failed. Check the backend terminal.",
        ) from exc


@app.get("/download/{file_id}")
def download(file_id: str):
    try:
        safe_id = str(UUID(file_id))
    except ValueError:
        raise HTTPException(status_code=404, detail="File not found")

    file_path = (OUTPUT_DIR / f"{safe_id}.pptx").resolve()

    if file_path.parent != OUTPUT_DIR.resolve() or not file_path.is_file():
        raise HTTPException(status_code=404, detail="File not found")

    return FileResponse(
        path=file_path,
        filename="AI_Presentation.pptx",
        media_type=(
            "application/vnd.openxmlformats-officedocument."
            "presentationml.presentation"
        ),
    )
