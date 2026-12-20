# Document AI Agent Backend

A single LangChain agent connected to DeepSeek that generates real downloadable:
- PowerPoint (`.pptx`) using `python-pptx`
- PDF (`.pdf`) using ReportLab
- Word (`.docx`) using `python-docx`
- Excel (`.xlsx`) using `openpyxl`

## 1. Requirements
- Python 3.10+
- DeepSeek API key

## 2. Setup

Create and activate a virtual environment:

```bash
python -m venv .venv
```

Windows PowerShell:
```powershell
.venv\Scripts\Activate.ps1
```

Install dependencies:
```bash
pip install -r requirements.txt
```

Copy `.env.example` to `.env`, then add your DeepSeek API key:

```env
DEEPSEEK_API_KEY=your_actual_key
DEEPSEEK_MODEL=deepseek-chat
DEEPSEEK_BASE_URL=https://api.deepseek.com
BACKEND_BASE_URL=http://localhost:8000
CORS_ORIGINS=http://localhost:3000,http://localhost:5173
```

## 3. Run

From the project root:

```bash
uvicorn app.main:app --reload
```

Open:
- API docs: http://localhost:8000/docs
- Health: http://localhost:8000/health

## 4. Generate a file

POST `http://localhost:8000/generate`

JSON body:
```json
{
  "request": "Create a professional 12-slide PowerPoint explaining LangChain for beginner developers. Include architecture and code examples."
}
```

Another example:
```json
{
  "request": "Create a PDF study guide explaining supervised and unsupervised machine learning."
}
```

Excel example:
```json
{
  "request": "Create an Excel monthly expense tracker with columns for date, category, description, amount and payment method. Include five example rows."
}
```

A successful response includes:
```json
{
  "status": "success",
  "message": "Your file has been generated successfully.",
  "file_id": "generated-id",
  "filename": "LangChain_....pptx",
  "download_url": "http://localhost:8000/download/generated-id",
  "agent_output": "..."
}
```

The frontend should use the returned `download_url` to download the file.

## 5. Important implementation notes

- DeepSeek generates document content and chooses a tool; it does not execute arbitrary Python.
- The Python tools are fixed, trusted functions.
- Generated files are stored in `generated_files/`.
- This starter project has local file storage. For production, add authentication, per-user access control, file-size limits, cleanup/retention, rate limiting, and object storage such as S3.
- Do not expose this API publicly without authentication and abuse protection.
- The download endpoint uses a generated file ID rather than accepting a filesystem path.
- Test the installed LangChain package versions together in a virtual environment. If the agent import path differs in your environment, check the installed `langchain-classic` version.
