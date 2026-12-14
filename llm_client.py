import os
from pathlib import Path

from dotenv import load_dotenv
from openai import (
    APIConnectionError,
    APIResponseValidationError,
    APIStatusError,
    APITimeoutError,
    OpenAI,
)


def create_client() -> tuple[OpenAI, str]:
    load_dotenv(Path(__file__).with_name(".env"))

    api_key = (os.getenv("LLM_API_KEY") or "").strip()
    base_url = (os.getenv("LLM_BASE_URL") or "").strip()
    model = (os.getenv("LLM_MODEL") or "").strip()

    if not api_key or api_key == "your_api_key_here":
        raise ValueError("LLM_API_KEY is missing or still set to the placeholder in environment or .env")
    if not base_url or not model:
        raise ValueError("LLM_BASE_URL and LLM_MODEL are required in environment or .env")

    return OpenAI(api_key=api_key, base_url=base_url, timeout=30.0), model


def main() -> None:
    try:
        client, model = create_client()

        with client:
            response = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "user", "content": "Hello! Please indicate if the connection is successful."}
                ],
            )

        print(f"Connection successful. Model: {model}")
        content = response.choices[0].message.content if response.choices else None
        print(content or "(No text response)")
    except ValueError as exc:
        raise SystemExit(str(exc)) from None
    except APITimeoutError:
        raise SystemExit("API request timed out. Check your connection or try again.") from None
    except APIConnectionError:
        raise SystemExit("API connection could not be established. Check LLM_BASE_URL and your internet connection.") from None
    except APIResponseValidationError as exc:
        raise SystemExit(f"API returned an unexpected response (HTTP {exc.status_code}): {exc.message}") from None
    except APIStatusError as exc:
        raise SystemExit(f"API request failed: {exc.message}") from None


if __name__ == "__main__":
    main()
