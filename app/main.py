import logging

from fastapi import FastAPI

from app.api.generate import router as generate_router

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)

app = FastAPI(title="Document Generator", version="1.0.0")
app.include_router(generate_router)
