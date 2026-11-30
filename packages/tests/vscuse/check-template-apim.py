"""Verify the model routes with one template credential before switching CI."""

import os
import sys

import httpx
from openai import APIConnectionError, APIStatusError, AzureOpenAI, OpenAI


GATEWAY = "https://apim-ai-atktest1022.azure-api.net"


def check_routes(key, http):
    def azure(version):
        return AzureOpenAI(
            azure_endpoint=GATEWAY, api_version=version, api_key=key,
            http_client=http, max_retries=0,
        )

    v1 = OpenAI(base_url=f"{GATEWAY}/openai/v1", api_key=key, http_client=http, max_retries=0)

    def chat(client, model):
        result = client.chat.completions.create(
            model=model, messages=[{"role": "user", "content": "Reply OK."}], max_tokens=8,
        )
        return bool(result.choices and (result.choices[0].message.content or "").strip())

    def embed(client):
        result = client.embeddings.create(model="text-embedding-ada-002", input=["routing check"])
        return bool(result.data and len(result.data[0].embedding) == 1536)

    passed = True
    for label, probe in [
        ("Azure chat (2024-12-01-preview)", lambda: chat(azure("2024-12-01-preview"), "gpt-4.1")),
        ("Azure chat (2024-10-21)", lambda: chat(azure("2024-10-21"), "gpt-4.1")),
        ("OpenAI v1 chat", lambda: chat(v1, "gpt-4o-mini")),
        ("Azure embeddings (2024-02-01)", lambda: embed(azure("2024-02-01"))),
        ("OpenAI v1 embeddings", lambda: embed(v1)),
    ]:
        try:
            status = "PASS" if probe() else "FAIL (unexpected response shape)"
        except APIStatusError as error:
            status = f"FAIL (HTTP {error.status_code})"
        except APIConnectionError:
            status = "FAIL (connection error)"
        print(f"{label}: {status}")
        passed &= status == "PASS"
    return passed


if __name__ == "__main__":
    key = os.environ.get("AZURE_OPENAI_API_KEY", "").strip()
    if os.environ.get("AZURE_OPENAI_ENDPOINT") != GATEWAY or not key:
        sys.exit("Set AZURE_OPENAI_ENDPOINT to the APIM root and supply AZURE_OPENAI_API_KEY.")
    with httpx.Client(follow_redirects=False, timeout=30) as http:
        sys.exit(0 if check_routes(key, http) else 1)
