import os
from typing import Type, TypeVar
from pydantic import BaseModel, ValidationError
from google import genai
from google.genai import types

T = TypeVar("T", bound=BaseModel)

def _get_client() -> genai.Client:
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise ValueError("GEMINI_API_KEY is not set.")
    return genai.Client(api_key=api_key)

def extract_structured(
    raw_text: str,
    schema: Type[T],
    instruction: str,
    model: str = "gemini-3.5-flash-lite",
) -> T:
    client = _get_client()
    config = types.GenerateContentConfig(
        temperature=0.0,
        response_mime_type="application/json",
        response_schema=schema,
        system_instruction=instruction,
    )

    response = client.models.generate_content(
        model=model,
        contents=raw_text,
        config=config,
    )
    raw_json = response.text

    try:
        return schema.model_validate_json(raw_json)
    except ValidationError as err:
        repair_prompt = (
            f"The previous JSON failed schema validation:\n{err}\n\n"
            f"Previous output:\n{raw_json}\n\n"
            "Fix the JSON to strictly match the schema without inventing any facts."
        )
        retry_response = client.models.generate_content(
            model=model,
            contents=repair_prompt,
            config=config,
        )
        return schema.model_validate_json(retry_response.text)
