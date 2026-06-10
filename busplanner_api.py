from fastapi import FastAPI, UploadFile, File
import shutil, subprocess

app = FastAPI()

@app.post("/busplanning")
async def generate(file: UploadFile = File(...)):
    with open("input.xlsx","wb") as f:
        shutil.copyfileobj(file.file, f)
    subprocess.run(["python","busplanner_agent.py"])
    return {"status":"ok"}
