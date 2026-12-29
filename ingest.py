import os
from pathlib import Path
from typing import Type, TypeVar
from google import genai
from google.genai import types
from pydantic import BaseModel

T = TypeVar("T", bound=BaseModel)


def _load_dotenv_if_needed() -> None:
    if os.getenv("GEMINI_API_KEY", "").strip():
        return
    base_dir = Path(__file__).resolve().parent
    for env_path in (base_dir / ".env", base_dir / "jobhunter_data" / ".env"):
        if not env_path.is_file():
            continue
        for raw in env_path.read_text(encoding="utf-8-sig").splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = k.strip()
            v = v.strip().strip('"').strip("'")
            if k and k not in os.environ:
                os.environ[k] = v
        if os.getenv("GEMINI_API_KEY", "").strip():
            return


def _get_client() -> genai.Client:
    _load_dotenv_if_needed()
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise ValueError("GEMINI_API_KEY is not set.")
    return genai.Client(api_key=api_key)


def extract_structured(
    text: str,
    schema: Type[T],
    instruction: str,
    model: str = "gemini-3.5-flash-lite",
) -> T:
    client = _get_client()
    response = client.models.generate_content(
        model=model,
        contents=f"{instruction}\n\nTEXT:\n{text}",
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=schema,
            temperature=0.0,
        ),
    )
    if response.parsed is not None:
        return response.parsed
    return schema.model_validate_json(response.text)