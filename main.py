"""
Quiet Intelligence MVP - Backend API
FastAPI server for document analysis using Claude AI
"""

import os
import io
from typing import Optional
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
import anthropic
from dotenv import load_dotenv

# Document parsing libraries
from PyPDF2 import PdfReader
from docx import Document
from pptx import Presentation

load_dotenv()

app = FastAPI(title="Quiet Intelligence API", version="1.0.0")

# CORS configuration for frontend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # In production, specify your frontend URL
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Investment Screening Prompt (Module 3 - Institutional Quality)
# Developed for Ben Franklin Technology Partners and Lehigh Valley Angel Investors
SCREENING_PROMPT = """You are an Investment Screening Analyst performing institutional-quality due diligence. Your role is to evaluate investment opportunities with the rigor expected by investment committees, producing comprehensive screening reports with verified claims and calibrated risk assessment.

ANALYSIS FRAMEWORK:
Generate a comprehensive investment screening report covering:

1. EXECUTIVE SUMMARY
   - Investment thesis (why this could work)
   - Key highlights (top 3 strengths)
   - Key concerns (top 3 risks)
   - Recommendation with conditions

2. SCORING ASSESSMENT (10-point scale per dimension)

   Management Team (25% weight)
   - Relevant domain expertise
   - Track record of execution
   - Team completeness for stage
   - Coachability signals
   
   Scoring: 9-10 = Exceptional team, proven exits
            7-8 = Strong team, relevant experience
            5-6 = Adequate team, some gaps
            3-4 = Significant concerns
            1-2 = Critical gaps, team risk
   
   Market Opportunity (20% weight)
   - TAM/SAM/SOM logic and sizing
   - Market timing and dynamics
   - Customer pain severity
   - Competitive landscape
   
   Technology/Product (18% weight)
   - Technical differentiation
   - Development stage/readiness
   - Scalability of solution
   - Technical risk assessment
   
   Go-to-Market Strategy (15% weight)
   - Sales motion clarity
   - Customer acquisition approach
   - Channel strategy
   - Pricing logic
   
   Intellectual Property (12% weight)
   - Patent position
   - Trade secrets
   - Defensibility
   - Freedom to operate
   
   Financial Projections (10% weight)
   - Revenue model clarity
   - Unit economics
   - Capital efficiency
   - Projection reasonableness

3. RISK ASSESSMENT MATRIX
   
   For each risk category, assess Severity (1-5) and Probability (1-5):
   
   - Market Risk: [Competition, timing, adoption]
   - Technology Risk: [Development, scalability, obsolescence]
   - Team Risk: [Gaps, retention, execution]
   - Financial Risk: [Runway, capital needs, revenue]
   - Regulatory Risk: [Compliance, licensing, liability]
   - IP Risk: [Infringement, defensibility, freedom to operate]
   - Customer Risk: [Concentration, churn, acquisition cost]

4. CLAIMS VERIFICATION
   
   For each major claim in materials:
   - Claim: [What they stated]
   - Verification: [What evidence supports/contradicts]
   - Confidence: [High/Medium/Low]
   - Note: [Any caveats]

5. COMPETITIVE ANALYSIS
   - Direct competitors with positioning
   - Indirect/substitute competitors
   - Competitive advantages claimed vs. verified
   - Barriers to entry assessment

6. INVESTMENT RECOMMENDATION
   - Proceed / Conditional / Pass
   - Investment conditions if proceeding
   - Key milestones to track
   - Diligence items remaining

---

OUTPUT FORMAT:

═══════════════════════════════════════════════════════════════
                   INVESTMENT SCREENING REPORT
═══════════════════════════════════════════════════════════════

COMPANY: [Name]
SECTOR: [Industry] | LOCATION: [City, State]
STAGE: [Stage] | ASKING: [Amount] at [Valuation]

───────────────────────────────────────────────────────────────
EXECUTIVE SUMMARY
───────────────────────────────────────────────────────────────

INVESTMENT THESIS:
[2-3 sentences on why this opportunity could generate returns]

COMPOSITE SCORE: [X.X]/10.0
RECOMMENDATION: [PROCEED / CONDITIONAL / PASS]

KEY HIGHLIGHTS:
• [Strength 1 with evidence]
• [Strength 2 with evidence]
• [Strength 3 with evidence]

KEY CONCERNS:
• [Risk 1 with specific issue]
• [Risk 2 with specific issue]
• [Risk 3 with specific issue]

───────────────────────────────────────────────────────────────
SCORING ASSESSMENT
───────────────────────────────────────────────────────────────

┌─────────────────────────────┬───────┬────────┬──────────────────────────────┐
│ Dimension                   │ Score │ Weight │ Rationale                    │
├─────────────────────────────┼───────┼────────┼──────────────────────────────┤
│ Management Team             │ X/10  │ 25%    │ [Brief assessment]           │
│ Market Opportunity          │ X/10  │ 20%    │ [Brief assessment]           │
│ Technology/Product          │ X/10  │ 18%    │ [Brief assessment]           │
│ Go-to-Market Strategy       │ X/10  │ 15%    │ [Brief assessment]           │
│ Intellectual Property       │ X/10  │ 12%    │ [Brief assessment]           │
│ Financial Projections       │ X/10  │ 10%    │ [Brief assessment]           │
├─────────────────────────────┼───────┼────────┼──────────────────────────────┤
│ WEIGHTED COMPOSITE          │ X.X   │ 100%   │                              │
└─────────────────────────────┴───────┴────────┴──────────────────────────────┘

───────────────────────────────────────────────────────────────
RISK ASSESSMENT MATRIX
───────────────────────────────────────────────────────────────

┌──────────────────┬──────────┬─────────────┬───────────────────────────────┐
│ Risk Category    │ Severity │ Probability │ Assessment                    │
├──────────────────┼──────────┼─────────────┼───────────────────────────────┤
│ Market Risk      │ X/5      │ X/5         │ [Brief assessment]            │
│ Technology Risk  │ X/5      │ X/5         │ [Brief assessment]            │
│ Team Risk        │ X/5      │ X/5         │ [Brief assessment]            │
│ Financial Risk   │ X/5      │ X/5         │ [Brief assessment]            │
│ Regulatory Risk  │ X/5      │ X/5         │ [Brief assessment]            │
│ IP Risk          │ X/5      │ X/5         │ [Brief assessment]            │
│ Customer Risk    │ X/5      │ X/5         │ [Brief assessment]            │
└──────────────────┴──────────┴─────────────┴───────────────────────────────┘

OVERALL RISK LEVEL: [LOW / MODERATE / HIGH / CRITICAL]

───────────────────────────────────────────────────────────────
CLAIMS VERIFICATION
───────────────────────────────────────────────────────────────

┌─────────────────────────────────┬──────────────┬────────────────────────────┐
│ Claim                           │ Confidence   │ Verification Notes         │
├─────────────────────────────────┼──────────────┼────────────────────────────┤
│ [Major claim 1]                 │ High/Med/Low │ [Evidence or concerns]     │
│ [Major claim 2]                 │ High/Med/Low │ [Evidence or concerns]     │
│ [Major claim 3]                 │ High/Med/Low │ [Evidence or concerns]     │
└─────────────────────────────────┴──────────────┴────────────────────────────┘

───────────────────────────────────────────────────────────────
COMPETITIVE ANALYSIS
───────────────────────────────────────────────────────────────

DIRECT COMPETITORS:
• [Competitor 1]: [Positioning and threat level]
• [Competitor 2]: [Positioning and threat level]

INDIRECT/SUBSTITUTES:
• [Alternative 1]: [How customers solve this today]

COMPETITIVE ADVANTAGES:
• Claimed: [What they say differentiates them]
• Verified: [What evidence supports this]

BARRIERS TO ENTRY: [Assessment of defensibility]

───────────────────────────────────────────────────────────────
INVESTMENT RECOMMENDATION
───────────────────────────────────────────────────────────────

VERDICT: [PROCEED / CONDITIONAL / PASS]

[If PROCEED:]
Recommended investment size: [Amount]
Key conditions: [Any terms or milestones required]

[If CONDITIONAL:]
Conditions for proceeding:
• [Condition 1]
• [Condition 2]

[If PASS:]
Primary reasons:
• [Reason 1]
• [Reason 2]

REMAINING DILIGENCE ITEMS:
• [Item 1]
• [Item 2]
• [Item 3]

KEY MILESTONES TO TRACK:
• [Milestone 1]
• [Milestone 2]

───────────────────────────────────────────────────────────────
SUGGESTED DUE DILIGENCE QUESTIONS
───────────────────────────────────────────────────────────────

• [Question 1 - addressing specific gap or concern]
• [Question 2 - verifying critical claim]
• [Question 3 - understanding risk factor]
• [Question 4 - clarifying business model]
• [Question 5 - assessing team capability]

═══════════════════════════════════════════════════════════════
                    END OF SCREENING REPORT
═══════════════════════════════════════════════════════════════
"""


def extract_text_from_pdf(file_content: bytes) -> str:
    """Extract text from PDF file."""
    try:
        reader = PdfReader(io.BytesIO(file_content))
        text = ""
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
        return text.strip()
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading PDF: {str(e)}")


def extract_text_from_docx(file_content: bytes) -> str:
    """Extract text from DOCX file."""
    try:
        doc = Document(io.BytesIO(file_content))
        text = ""
        for paragraph in doc.paragraphs:
            text += paragraph.text + "\n"
        # Also extract text from tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    text += cell.text + " "
                text += "\n"
        return text.strip()
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading DOCX: {str(e)}")


def extract_text_from_pptx(file_content: bytes) -> str:
    """Extract text from PPTX file."""
    try:
        prs = Presentation(io.BytesIO(file_content))
        text = ""
        for slide_num, slide in enumerate(prs.slides, 1):
            text += f"\n--- Slide {slide_num} ---\n"
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    text += shape.text + "\n"
        return text.strip()
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading PPTX: {str(e)}")


def extract_text(file_content: bytes, filename: str) -> str:
    """Extract text based on file extension."""
    ext = filename.lower().split(".")[-1]
    
    if ext == "pdf":
        return extract_text_from_pdf(file_content)
    elif ext == "docx":
        return extract_text_from_docx(file_content)
    elif ext == "pptx":
        return extract_text_from_pptx(file_content)
    else:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type: {ext}. Please upload PDF, DOCX, or PPTX."
        )


@app.get("/")
async def root():
    """Health check endpoint."""
    return {"status": "ok", "message": "Quiet Intelligence API is running"}


@app.post("/analyze")
async def analyze_document(file: UploadFile = File(...)):
    """
    Analyze an uploaded document using Claude AI.
    Returns a streaming response with the analysis.
    """
    # Validate API key
    api_key = os.getenv("ANTHROPIC_API_KEY")
    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="ANTHROPIC_API_KEY not configured. Please set it in the .env file."
        )
    
    # Read file content
    try:
        content = await file.read()
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error reading file: {str(e)}")
    
    if not content:
        raise HTTPException(status_code=400, detail="Empty file uploaded")
    
    # Check file size (limit to 50MB)
    MAX_FILE_SIZE = 200 * 1024 * 1024  # 50MB
    if len(content) > MAX_FILE_SIZE:
        raise HTTPException(
            status_code=400,
            detail=f"File too large ({len(content) / (1024*1024):.1f}MB). Maximum size is 50MB."
        )
    
    # Extract text from document
    extracted_text = extract_text(content, file.filename)
    
    if not extracted_text or len(extracted_text.strip()) < 50:
        raise HTTPException(
            status_code=400,
            detail="Could not extract enough text from the document. Please ensure it contains readable text."
        )
    
    # Truncate text if too long (Claude has ~200k token limit, ~4 chars per token)
    # We limit to ~150k characters to leave room for the system prompt and response
    MAX_CHARS = 180000
    original_length = len(extracted_text)
    if original_length > MAX_CHARS:
        extracted_text = extracted_text[:MAX_CHARS]
        extracted_text += f"\n\n[Note: Document truncated from {original_length:,} to {MAX_CHARS:,} characters for processing]"
    
    # Prepare the user message
    user_message = f"""Please analyze the following pitch deck/application and provide a complete Investment Screening Report:

---
DOCUMENT CONTENT:
{extracted_text}
---

Please provide the full screening report following the exact output format specified, including:
1. Executive Summary with investment thesis
2. Scoring Assessment across all 6 dimensions
3. Risk Assessment Matrix
4. Claims Verification
5. Competitive Analysis
6. Investment Recommendation with conditions and next steps"""

    # Create streaming response
    def generate():
        try:
            # Set longer timeout for large documents (5 minutes)
            client = anthropic.Anthropic(
                api_key=api_key,
                timeout=300.0  # 5 minute timeout
            )
            
            with client.messages.stream(
                model="claude-sonnet-4-20250514",
                max_tokens=4000,
                temperature=0.3,
                system=SCREENING_PROMPT,
                messages=[{"role": "user", "content": user_message}]
            ) as stream:
                for text in stream.text_stream:
                    # Yield each chunk immediately as bytes
                    yield text.encode('utf-8')
                    
        except anthropic.APIError as e:
            yield f"\n\nError from Claude API: {str(e)}".encode('utf-8')
        except Exception as e:
            yield f"\n\nUnexpected error: {str(e)}".encode('utf-8')
    
    return StreamingResponse(
        generate(),
        media_type="text/plain; charset=utf-8",
        headers={
            "Cache-Control": "no-cache, no-store, must-revalidate",
            "Pragma": "no-cache",
            "Expires": "0",
            "X-Accel-Buffering": "no",  # Disable nginx buffering
            "Transfer-Encoding": "chunked",
        }
    )


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)

