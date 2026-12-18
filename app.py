from __future__ import annotations

import os
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from backend.docx_exporter import export_answer_key_docx, export_question_paper_docx
from backend.gemini_service import (
    cross_check_bank_with_ai,
    extract_questions_with_gemini,
    generate_sets_with_gemini,
)
from backend.generator import (
    generate_three_sets,
    summarize_set_syllabus_coverage,
    verify_question_bank,
)
from backend.models import GeneratedSet, PaperHeaderMeta, QuestionBank, VerificationReport
from backend.parsers import norm_key, parse_excel_bytes, parse_uploaded_files
from backend.templates import build_excel_template, build_word_template

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"


def _load_local_env() -> None:
    env_path = BASE_DIR / ".env"
    if not env_path.exists():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        if k and k not in os.environ:
            os.environ[k] = v


_load_local_env()
DEFAULT_GEMINI_MODEL = os.environ.get("GEMINI_DEFAULT_MODEL", "gemini-3.5-flash-lite")

app = FastAPI(title="Academic Question Paper Generator", version="1.1.0")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


class ParseResponse(BaseModel):
    bank: QuestionBank
    report: VerificationReport
    used_gemini: bool = False


class GenerateRequest(BaseModel):
    bank: QuestionBank
    seed: Optional[int] = None
    use_gemini: bool = False
    ai_cross_check: Optional[bool] = None
    gemini_api_key: Optional[str] = None
    gemini_model: str = DEFAULT_GEMINI_MODEL


class CrossCheckRequest(BaseModel):
    bank: QuestionBank
    gemini_api_key: Optional[str] = None
    gemini_model: str = DEFAULT_GEMINI_MODEL


class GenerateResponse(BaseModel):
    sets: list[GeneratedSet]
    overlap_summary: dict[str, int]
    syllabus_coverage: dict[str, list[str]] = Field(default_factory=dict)
    quality_notes: list[str] = Field(default_factory=list)
    used_gemini: bool = False
    verified_bank: Optional[QuestionBank] = None


class ExportPaperRequest(BaseModel):
    sets: list[GeneratedSet]
    include_set_label: bool = True
    use_template: bool = True
    header_meta: Optional[PaperHeaderMeta] = None


class ExportAnswerKeyRequest(BaseModel):
    sets: list[GeneratedSet]
    use_template: bool = True
    header_meta: Optional[PaperHeaderMeta] = None


@app.get("/")
async def index():
    return FileResponse(str(STATIC_DIR / "index.html"))


@app.get("/api/config")
async def get_config():
    return {
        "has_env_key": bool(os.environ.get("GEMINI_API_KEY", "").strip()),
        "default_model": DEFAULT_GEMINI_MODEL,
    }


@app.post("/api/parse", response_model=ParseResponse)
async def parse_files(
    files: list[UploadFile] = File(...),
    use_gemini: bool = Form(False),
    gemini_api_key: Optional[str] = Form(None),
    gemini_model: str = Form(DEFAULT_GEMINI_MODEL),
):
    if not files:
        raise HTTPException(status_code=400, detail="Please upload at least one Question Bank file.")

    loaded: list[tuple[str, bytes]] = []
    for f in files:
        content = await f.read()
        loaded.append((f.filename or "upload", content))

    if use_gemini:
        try:
            bank, dedup_counts = extract_questions_with_gemini(
                loaded,
                api_key=gemini_api_key,
                model_name=gemini_model,
            )
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except Exception as exc:
            raise HTTPException(status_code=502, detail=f"Gemini extraction failed: {exc}") from exc
    else:
        bank, dedup_counts = parse_uploaded_files(loaded)

    report = verify_question_bank(bank, dedup_counts)
    return ParseResponse(bank=bank, report=report, used_gemini=use_gemini)


@app.post("/api/load-sample", response_model=ParseResponse)
async def load_sample_bank():
    sample_bytes = build_excel_template(populated_full_sample=True)
    bank = QuestionBank()
    parse_excel_bytes(sample_bytes, "Sample_Question_Bank_Full.xlsx", bank)
    report = verify_question_bank(bank, {})
    return ParseResponse(bank=bank, report=report, used_gemini=False)


def _compute_overlap_summary(sets: list[GeneratedSet]) -> dict[str, int]:
    def repeats(lists, key_fn) -> int:
        seen: set[str] = set()
        rep = 0
        for lst in lists:
            for item in lst:
                k = key_fn(item)
                if k in seen:
                    rep += 1
                else:
                    seen.add(k)
        return rep

    return {
        "mcqs": repeats([s.mcqs for s in sets], lambda x: norm_key(x.question)),
        "fill_blanks": repeats([s.fill_blanks for s in sets], lambda x: norm_key(x.question)),
        "match_pairs": repeats([s.match_items for s in sets], lambda x: norm_key(x.column_a)),
        "two_marks": repeats([s.two_marks for s in sets], lambda x: norm_key(x.question)),
        "three_marks": repeats([s.three_marks for s in sets], lambda x: norm_key(x.question)),
        "five_marks": repeats([s.five_marks for s in sets], lambda x: norm_key(x.question)),
    }


@app.post("/api/cross-check", response_model=ParseResponse)
async def cross_check_bank(req: CrossCheckRequest):
    try:
        verified_bank, notes = cross_check_bank_with_ai(
            req.bank,
            api_key=req.gemini_api_key,
            model_name=req.gemini_model,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"AI Cross-Check failed: {exc}") from exc

    verified_bank.parse_notes = notes + [
        n for n in verified_bank.parse_notes if n not in notes
    ]
    report = verify_question_bank(verified_bank)
    return ParseResponse(bank=verified_bank, report=report, used_gemini=True)


@app.post("/api/generate", response_model=GenerateResponse)
async def generate_sets(req: GenerateRequest):
    report = verify_question_bank(req.bank)
    if not report.can_generate:
        raise HTTPException(
            status_code=400,
            detail="; ".join(report.errors) or "Question bank does not have enough questions.",
        )

    working_bank = req.bank
    precheck_notes: list[str] = []
    should_ai_check = req.use_gemini if req.ai_cross_check is None else req.ai_cross_check
    already_checked = (
        req.bank.metadata.get("_ai_checked") == "1"
        and not any(mp.is_pre_shuffled for mp in req.bank.match_pairs)
    )
    if should_ai_check and already_checked:
        precheck_notes = ["AI Cross-Check already verified for this Question Bank."]
    elif should_ai_check:
        try:
            working_bank, precheck_notes = cross_check_bank_with_ai(
                req.bank,
                api_key=req.gemini_api_key,
                model_name=req.gemini_model,
            )
        except ValueError as exc:
            if req.use_gemini:
                raise HTTPException(status_code=400, detail=str(exc)) from exc
            precheck_notes = [f"AI Cross-Check skipped: {exc}"]
        except Exception as exc:
            print(f"[WARN] AI cross-check failed before set generation: {exc}")
            precheck_notes = [
                f"AI Cross-Check returned an error ({str(exc)[:140]}); proceeding with local verification."
            ]

    quality_notes: list[str] = list(precheck_notes)
    used_gemini = False
    if req.use_gemini:
        try:
            sets, sel_notes = generate_sets_with_gemini(
                working_bank,
                api_key=req.gemini_api_key,
                model_name=req.gemini_model,
                seed=req.seed,
            )
            quality_notes.extend(sel_notes)
            used_gemini = True
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except Exception as exc:
            print(f"[WARN] Gemini generation failed, falling back to deterministic engine: {exc}")
            sets = generate_three_sets(working_bank, seed=req.seed)
            quality_notes.append(
                f"Gemini API returned an error ({str(exc)[:140]}); generated using the verified offline engine instead."
            )
    else:
        sets = generate_three_sets(working_bank, seed=req.seed)

    overlap = _compute_overlap_summary(sets)
    coverage = summarize_set_syllabus_coverage(sets, working_bank)
    return GenerateResponse(
        sets=sets,
        overlap_summary=overlap,
        syllabus_coverage=coverage,
        quality_notes=quality_notes,
        used_gemini=used_gemini,
        verified_bank=working_bank if should_ai_check else None,
    )


@app.post("/api/export/paper")
async def export_paper(req: ExportPaperRequest):
    docx_bytes = export_question_paper_docx(
        req.sets,
        include_set_label=req.include_set_label,
        use_template=req.use_template,
        header_meta=req.header_meta,
    )
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": 'attachment; filename="Question_Papers_Set_A_B_C.docx"'
        },
    )


@app.post("/api/export/answer-key")
async def export_answer_key(req: ExportAnswerKeyRequest):
    docx_bytes = export_answer_key_docx(
        req.sets,
        use_template=req.use_template,
        header_meta=req.header_meta,
    )
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": 'attachment; filename="Answer_Keys_Set_A_B_C.docx"'
        },
    )


@app.get("/api/templates/excel")
async def download_excel_template():
    data = build_excel_template(populated_full_sample=False)
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": 'attachment; filename="Question_Bank_Template.xlsx"'
        },
    )


@app.get("/api/templates/excel-sample")
async def download_excel_sample():
    data = build_excel_template(populated_full_sample=True)
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": 'attachment; filename="Sample_Question_Bank_Full.xlsx"'
        },
    )


@app.get("/api/templates/word")
async def download_word_template():
    data = build_word_template()
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": 'attachment; filename="Question_Bank_Template.docx"'
        },
    )


if __name__ == "__main__":
    import uvicorn

    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=False)
