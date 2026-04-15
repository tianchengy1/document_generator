from pathlib import Path


BASE_DIR = Path(__file__).parent.parent


class Settings:
    TEMPLATE_DIR: Path = BASE_DIR / "templates"
    OUTPUT_DIR: Path = BASE_DIR / "outputs"

    SCAN_MAX_ROW: int = 100
    SCAN_MAX_COL: int = 10

    PLACEHOLDER_PATTERN: str = r"\$\{([^}]+)\}"
    MISSING_FIELD_STRATEGY: str = "empty"

    LIBREOFFICE_PATH: str = ""
    PDF_TIMEOUT_SECONDS: int = 120
    KEEP_INTERMEDIATE_FILES: bool = True


settings = Settings()
