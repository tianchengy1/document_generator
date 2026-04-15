from fastapi import FastAPI

from app.api.generate import router as generate_router

app = FastAPI(title="Document Generator", version="1.0.0")
app.include_router(generate_router)
