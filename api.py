from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
from motor.motor_asyncio import AsyncIOMotorClient
import datetime
from bson.objectid import ObjectId
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import tempfile
from typing import List, Tuple, Dict

# --- Initialization ---
app = FastAPI(title="AI Boss Backend")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Database Layer: MongoDB Connection
client = AsyncIOMotorClient("mongodb://localhost:27017")
db = client.ai_boss_db


# --- Data Models ---
class ProjectCreate(BaseModel):
    """
    Incoming payload from the FRONTEND block in the architecture diagram.
    """
    title: str
    description: str
    team_size: int


class SubtaskOut(BaseModel):
    """
    Representation of a subtask flowing from
    LLM → ML Engine → Backend API → Frontend / Excel export.
    """
    name: str
    duration: float
    status: str = "Pending"
    risk_level: str = "Medium"


class ProjectCreateResponse(BaseModel):
    project_id: str
    tasks: List[str]
    risk_level: str
    qualitative_risks: str


# --- LLM MODULE (Generation) ---
def llm_generate_subtasks_and_risks(
    title: str, description: str, team_size: int
) -> Tuple[List[str], str]:
    """
    Stub implementation of the LLM MODULE from the architecture diagram.

    In a real system this would call an LLM (OpenAI/Gemini/etc.) and return
    dynamically generated subtasks and qualitative risk insights.
    """
    base_tasks = [
        "Project kickoff and requirements clarification",
        "Architecture and technical design",
        "Core feature implementation",
        "Testing & QA",
        "Deployment & monitoring setup",
    ]

    risks = (
        "Potential delays due to unclear requirements and third-party dependencies. "
        "Monitor scope creep and ensure team has bandwidth for testing."
    )

    return base_tasks, risks


# --- MACHINE LEARNING ENGINE (Prediction) ---
def ml_predict_durations_and_risk(
    task_names: List[str], team_size: int
) -> Tuple[List[Dict[str, float]], str]:
    """
    Stub implementation of the MACHINE LEARNING ENGINE from the architecture diagram.

    Simulates:
    - Regression model: predicted task durations
    - Classification model: overall project risk level
    """
    subtasks: List[Dict[str, float]] = []

    # Simple heuristic so values depend on team size and task length
    for name in task_names:
        base = 3.0 + len(name) / 15.0
        team_factor = max(0.5, 6 - team_size * 0.3)
        duration = round(base * team_factor, 1)
        subtasks.append({"name": name, "duration": duration})

    # Overall risk level based on team capacity and number of tasks
    workload = len(task_names) / max(1, team_size)
    if workload <= 1.0:
        risk_level = "Low"
    elif workload <= 2.0:
        risk_level = "Medium"
    else:
        risk_level = "High"

    return subtasks, risk_level


# --- API Endpoints ---

@app.post("/create-project", response_model=ProjectCreateResponse)
async def create_project(project: ProjectCreate):
    """
    Orchestrates the full pipeline from the architecture diagram:

    FRONTEND → BACKEND API → LLM MODULE → MACHINE LEARNING ENGINE → DATABASE.
    """
    # 1) LLM MODULE: generate subtasks & qualitative risks
    generated_tasks, risks = llm_generate_subtasks_and_risks(
        project.title, project.description, project.team_size
    )

    # 2) MACHINE LEARNING ENGINE: predict durations & overall risk
    predicted_subtasks, risk_level = ml_predict_durations_and_risk(
        generated_tasks, project.team_size
    )

    # 3) DATABASE LAYER: store the enriched project document in MongoDB
    project_document = {
        "title": project.title,
        "description": project.description,
        "team_size": project.team_size,
        "subtasks": predicted_subtasks,
        "risk_score": risk_level,
        "qualitative_risks": risks,
        "created_at": datetime.datetime.utcnow(),
    }

    result = await db.projects.insert_one(project_document)

    return ProjectCreateResponse(
        project_id=str(result.inserted_id),
        tasks=generated_tasks,
        risk_level=risk_level,
        qualitative_risks=risks,
    )

@app.get("/dashboard-data")
async def get_dashboard():
    """Retrieves project details for the Dashboard Layer """
    cursor = db.projects.find().sort("created_at", -1)
    projects = await cursor.to_list(length=100)
    for p in projects:
        p["_id"] = str(p["_id"])
    return projects

@app.get("/project/{project_id}")
async def get_project(project_id: str):
    """Fetches a specific project by ID from MongoDB"""
    try:
        project = await db.projects.find_one({"_id": ObjectId(project_id)})
        if not project:
            raise HTTPException(status_code=404, detail="Project not found")
        project["_id"] = str(project["_id"])
        return project
    except Exception as e:
        raise HTTPException(status_code=404, detail="Project not found")

@app.get("/export-excel/{project_id}")
async def export_subtasks(project_id: str):
    """Generate and export subtasks to Excel (.xlsx) [cite: 213, 223]"""
    try:
        # Fetch project from MongoDB
        project = await db.projects.find_one({"_id": ObjectId(project_id)})
        if not project:
            raise HTTPException(status_code=404, detail="Project not found")
        
        # Create Excel workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Project Details"
        
        # Define styles
        header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Add project header
        ws['A1'] = "Project Details"
        ws['A1'].font = Font(bold=True, size=14)
        
        ws['A3'] = "Title:"
        ws['B3'] = project.get('title', 'N/A')
        ws['A4'] = "Description:"
        ws['B4'] = project.get('description', 'N/A')
        ws['A5'] = "Team Size:"
        ws['B5'] = project.get('team_size', 'N/A')
        ws['A6'] = "Risk Level:"
        ws['B6'] = project.get('risk_score', 'N/A')
        ws['A7'] = "Risks:"
        ws['B7'] = project.get('qualitative_risks', 'N/A')
        
        # Add subtasks table
        ws['A9'] = "Task Name"
        ws['B9'] = "Duration (days)"
        
        # Format headers
        for cell in ['A9', 'B9']:
            ws[cell].fill = header_fill
            ws[cell].font = header_font
            ws[cell].alignment = Alignment(horizontal='center')
            ws[cell].border = border
        
        # Add subtasks data
        subtasks = project.get('subtasks', [])
        for idx, task in enumerate(subtasks, start=10):
            ws[f'A{idx}'] = task.get('name', 'N/A')
            ws[f'B{idx}'] = task.get('duration', 0)
            ws[f'A{idx}'].border = border
            ws[f'B{idx}'].border = border
            ws[f'B{idx}'].alignment = Alignment(horizontal='center')
        
        # Adjust column widths
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 20
        
        # Save to temporary file
        temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
        wb.save(temp_file.name)
        temp_file.close()
        
        # Return the file
        return FileResponse(
            path=temp_file.name,
            filename=f"{project.get('title', 'project')}_subtasks.xlsx",
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))