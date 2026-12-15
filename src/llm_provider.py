import os
import time
import shutil
import tempfile
from pathlib import Path
from typing import Type, TypeVar
from pydantic import BaseModel
from dotenv import load_dotenv
from google import genai
from google.genai import types, errors as gemini_errors
from openai import OpenAI, RateLimitError, APIConnectionError, InternalServerError

load_dotenv()

T = TypeVar("T", bound=BaseModel)

DEFAULT_PROVIDER = os.getenv("LLM_PROVIDER", "gemini").strip().lower()

# 初始化 Gemini Client
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODELS = [
    os.getenv("GEMINI_MODEL", "gemini-3.8-flash"),
    "gemini-3.5-flash",
    "gemini-3.5-flash-lite",
]
gemini_client = genai.Client(api_key=GEMINI_API_KEY) if GEMINI_API_KEY else None

# 初始化 OpenAI Client
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "").strip()
OPENAI_CHAT_MODEL = os.getenv("OPENAI_CHAT_MODEL", "gpt-6.2-astra")
OPENAI_TRANSCRIBE_MODEL = os.getenv("OPENAI_TRANSCRIBE_MODEL", "gpt-transcribe")
openai_client = OpenAI(api_key=OPENAI_API_KEY) if OPENAI_API_KEY else None


def transcribe_audio_unified(audio_path: str, prompt: str, provider: str = None) -> str:
    """統一語音轉逐字稿介面：支援 gemini 與 openai"""
    active_provider = (provider or DEFAULT_PROVIDER).lower()
    audio_file_obj = Path(audio_path).resolve()

    if active_provider == "openai":
        if not openai_client:
            raise ValueError("已選擇 OpenAI，但找不到 OPENAI_API_KEY！")
        print(f"   🤖 [OpenAI / {OPENAI_TRANSCRIBE_MODEL}] 正在轉錄音檔...")
        for attempt in range(1, 4):
            try:
                with open(audio_file_obj, "rb") as f:
                    resp = openai_client.audio.transcriptions.create(
                        model=OPENAI_TRANSCRIBE_MODEL,
                        file=f,
                        language="zh",
                        prompt="以下為台灣軟體系統分析（SA）與 BPM 電子簽核會議討論，請使用繁體中文轉錄，保留 SQL、Table、BPM、FSe7en 等英文專有名詞。"
                    )
                return resp.text.strip()
            except (RateLimitError, APIConnectionError, InternalServerError) as e:
                wait_sec = 5 * attempt
                print(f"   ⚠️ OpenAI 暫時忙碌 ({e})，等待 {wait_sec} 秒後重試...")
                time.sleep(wait_sec)
        raise RuntimeError("OpenAI 語音轉錄重試 3 次皆失敗")

    else:
        if not gemini_client:
            raise ValueError("找不到 GEMINI_API_KEY！")
        uploaded_file = None
        temp_ascii_path = None
        try:
            temp_ascii_path = os.path.join(
                tempfile.gettempdir(),
                f"gemini_upload_{int(time.time())}{audio_file_obj.suffix.lower()}"
            )
            shutil.copy2(audio_path, temp_ascii_path)
            uploaded_file = gemini_client.files.upload(file=temp_ascii_path)

            last_error = None
            for model_name in GEMINI_MODELS:
                for attempt in range(1, 4):
                    try:
                        print(f"   🤖 [Gemini / {model_name}] 正在轉錄音檔...")
                        resp = gemini_client.models.generate_content(
                            model=model_name,
                            contents=[uploaded_file, prompt]
                        )
                        return resp.text.strip()
                    except gemini_errors.ServerError as e:
                        last_error = e
                        if e.code in (500, 502, 503, 504):
                            time.sleep(3 * (2 ** (attempt - 1)))
                        else:
                            raise
                    except gemini_errors.ClientError as e:
                        last_error = e
                        if e.code == 429:
                            time.sleep(15 * attempt)
                        else:
                            raise
            raise RuntimeError(f"Gemini 所有備援模型皆無法回應：{last_error}")
        finally:
            if temp_ascii_path and os.path.exists(temp_ascii_path):
                try:
                    os.remove(temp_ascii_path)
                except Exception:
                    pass
            if uploaded_file:
                try:
                    gemini_client.files.delete(name=uploaded_file.name)
                except Exception:
                    pass


def generate_structured_unified(
    prompt: str,
    response_schema: Type[T],
    temperature: float = 0.2,
    provider: str = None
) -> T:
    """統一結構化 JSON 輸出介面：直接回傳驗證後的 Pydantic 物件"""
    active_provider = (provider or DEFAULT_PROVIDER).lower()

    if active_provider == "openai":
        if not openai_client:
            raise ValueError("已選擇 OpenAI，但找不到 OPENAI_API_KEY！")
        for attempt in range(1, 4):
            try:
                print(f"   🤖 [OpenAI / {OPENAI_CHAT_MODEL}] 正在解析結構化規格...")
                resp = openai_client.beta.chat.completions.parse(
                    model=OPENAI_CHAT_MODEL,
                    messages=[
                        {"role": "system", "content": "你是一位精通台灣企業軟體系統分析與 BPM 開發的資深架構師，請嚴格依據指定 JSON Schema 輸出繁體中文結果。"},
                        {"role": "user", "content": prompt}
                    ],
                    response_format=response_schema,
                    temperature=temperature,
                )
                return resp.choices[0].message.parsed
            except (RateLimitError, APIConnectionError, InternalServerError) as e:
                wait_sec = 5 * attempt
                print(f"   ⚠️ OpenAI 暫時忙碌 ({e})，等待 {wait_sec} 秒後重試...")
                time.sleep(wait_sec)
        raise RuntimeError("OpenAI 結構化生成重試 3 次皆失敗")

    else:
        if not gemini_client:
            raise ValueError("找不到 GEMINI_API_KEY！")
        last_error = None
        for model_name in GEMINI_MODELS:
            for attempt in range(1, 4):
                try:
                    print(f"   🤖 [Gemini / {model_name}] 正在解析結構化規格...")
                    resp = gemini_client.models.generate_content(
                        model=model_name,
                        contents=prompt,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=response_schema,
                            temperature=temperature,
                        ),
                    )
                    return response_schema.model_validate_json(resp.text)
                except gemini_errors.ServerError as e:
                    last_error = e
                    if e.code in (500, 502, 503, 504):
                        time.sleep(3 * (2 ** (attempt - 1)))
                    else:
                        raise
                except gemini_errors.ClientError as e:
                    last_error = e
                    if e.code == 429:
                        time.sleep(15 * attempt)
                    else:
                        raise
        raise RuntimeError(f"Gemini 所有備援模型皆無法回應：{last_error}")