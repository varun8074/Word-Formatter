from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from src.routes import get_file

app = FastAPI(
    title="JSST Manuscript Formatter",
    version="1.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173","https://word-formatter-one.vercel.app/"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(get_file.router, prefix="/inp", tags=["Get Word File"])

@app.get("/")
def home():
    return {
        "message": "JSST Manuscript Formatter API is running"
    }