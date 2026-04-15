def normalize_field_name(field_name: str) -> str:
    """预留字段标准化逻辑。当前仅去除首尾空白。"""
    return field_name.strip()
