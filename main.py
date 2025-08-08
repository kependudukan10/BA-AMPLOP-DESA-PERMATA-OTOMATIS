import uvicorn
import uuid, os, shutil
from pathlib import Path
from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse, PlainTextResponse
import pandas as pd
from logic import process_file, export_output, generate_envelopes

TMP = Path("/tmp/desa_permata_online")
TMP.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="Desa Permata Online - No Template")

def session_dir(session_id: str) -> Path:
    p = TMP / session_id
    p.mkdir(parents=True, exist_ok=True)
    return p

@app.post("/upload")
async def upload(file: UploadFile = File(...)):
    if not file.filename.lower().endswith((".xlsx", ".xlsm", ".xls")):
        raise HTTPException(status_code=400, detail="File harus berformat .xlsx/.xlsm/.xls")
    session_id = uuid.uuid4().hex
    sd = session_dir(session_id)
    file_path = sd / "input.xlsx"
    contents = await file.read()
    file_path.write_bytes(contents)
    # quick validation: check sheet and column OPERATOR
    try:
        xls = pd.ExcelFile(str(file_path))
        if "KTP" not in xls.sheet_names:
            raise HTTPException(status_code=400, detail="Sheet 'KTP' tidak ditemukan")
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Error membaca file Excel: {e}")
    return {"session_id": session_id}

@app.get("/operators")
def get_operators(session_id: str):
    sd = session_dir(session_id)
    xls_path = sd / "input.xlsx"
    if not xls_path.exists():
        raise HTTPException(status_code=404, detail="Session not found")
    xls = pd.ExcelFile(str(xls_path))
    df_ktp = xls.parse("KTP")
    operators = sorted(df_ktp["OPERATOR"].dropna().unique().tolist())
    return {"operators": operators}

@app.post("/generate-ba")
def generate_ba(session_id: str = Form(...), operator: str = Form(...)):
    sd = session_dir(session_id)
    xls_path = sd / "input.xlsx"
    if not xls_path.exists():
        raise HTTPException(status_code=404, detail="Session not found")
    # reuse processing logic similar to original process_file
    xls = pd.ExcelFile(str(xls_path))
    df_ktp = xls.parse("KTP")
    df_kia = xls.parse("KIA")
    df_ktp = df_ktp[df_ktp["OPERATOR"] == operator].copy()
    df_kia = df_kia[df_kia["OPERATOR"] == operator].copy()

    df_ktp["NIK"] = df_ktp["NIK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_ktp["NO HP"] = df_ktp["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_kia["NIK ANAK"] = df_kia["NIK ANAK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_kia["NO HP"] = df_kia["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")

    df_ktp_out = df_ktp[["NAMA PENERIMA", "NIK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP"]]
    df_kia_out = df_kia[["NAMA PENERIMA", "NIK ANAK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP", "NAMA ANAK"]]

    out_dir = sd / "out"
    out_dir.mkdir(exist_ok=True)
    out_file = export_output(df_ktp_out, df_kia_out, operator, str(out_dir))
    if not out_file:
        raise HTTPException(status_code=500, detail="Gagal membuat file BA")
    return {"download_url": f"/download/{session_id}/{Path(out_file).name}"}

@app.post("/generate-envelope")
def generate_envelope(session_id: str = Form(...), operator: str = Form(...)):
    sd = session_dir(session_id)
    xls_path = sd / "input.xlsx"
    if not xls_path.exists():
        raise HTTPException(status_code=404, detail="Session not found")
    xls = pd.ExcelFile(str(xls_path))
    df_ktp = xls.parse("KTP")
    df_kia = xls.parse("KIA")
    df_ktp = df_ktp[df_ktp["OPERATOR"] == operator].copy()
    df_kia = df_kia[df_kia["OPERATOR"] == operator].copy()

    df_ktp["NIK"] = df_ktp["NIK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_ktp["NO HP"] = df_ktp["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_kia["NIK ANAK"] = df_kia["NIK ANAK"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")
    df_kia["NO HP"] = df_kia["NO HP"].apply(lambda x: str(x).strip().replace('.0', '') if pd.notna(x) else "")

    df_ktp_out = df_ktp[["NAMA PENERIMA", "NIK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP"]]
    df_kia_out = df_kia[["NAMA PENERIMA", "NIK ANAK", "ALAMAT", "KECAMATAN", "OPERATOR", "NO HP", "NAMA ANAK"]]

    out_dir = sd / "out"
    out_dir.mkdir(exist_ok=True)
    out_file = generate_envelopes(df_ktp_out, df_kia_out, operator, str(out_dir))
    if not out_file:
        raise HTTPException(status_code=500, detail="Gagal membuat amplop")
    return {"download_url": f"/download/{session_id}/{Path(out_file).name}"}

@app.get("/download/{session_id}/{filename}")
def download(session_id: str, filename: str):
    p = TMP / session_id / "out" / filename
    if not p.exists():
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(str(p), filename=filename)

if __name__ == "__main__":
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True)
