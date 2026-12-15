# Copyright (c) Microsoft Corporation.
# Licensed under the MIT license.

"""Optional offline check against installed real SDKs and rendered config modules.

Pass a directory containing one rendered config.py beneath each scoped family.
Only HTTP and token acquisition are replaced; SDK serialization, response/event
models, async context management, and token-provider integration remain real.
"""

import asyncio
import importlib.util
from importlib.metadata import version
import json
import os
from pathlib import Path
import sys

from azure.ai.projects.aio import AIProjectClient
from azure.core.credentials import AccessToken
from azure.identity.aio import AzureCliCredential, ManagedIdentityCredential
import httpx2
from openai import AsyncOpenAI, PermissionDeniedError


ROOT = Path(sys.argv[1])
os.environ.update(
    FOUNDRY_PROJECT_ENDPOINT="https://offline.services.ai.azure.com/api/projects/runtime-test",
    FOUNDRY_MODEL_DEPLOYMENT_NAME="chat-deployment",
    FOUNDRY_EMBEDDING_DEPLOYMENT_NAME="embedding-deployment",
    FOUNDRY_MANAGED_IDENTITY_CLIENT_ID="00000000-0000-0000-0000-000000000001",
    AZURE_SEARCH_KEY="offline-search-key",
    AZURE_SEARCH_ENDPOINT="https://offline.search.windows.net",
)
os.environ.pop("RUNNING_ON_AZURE", None)
clients = []
credentials = []
requests = []
deny_requests = False


class Credential:
    def __init__(self):
        self.closed = False
        credentials.append(self)

    async def get_token(self, *scopes, **kwargs):
        assert scopes == ("https://ai.azure.com/.default",), scopes
        return AccessToken("offline-sdk-contract-token", 9999999999)

    async def close(self):
        self.closed = True

    async def __aenter__(self):
        return self

    async def __aexit__(self, *args):
        await self.close()


async def respond(request):
    assert request.headers["authorization"] == "Bearer offline-sdk-contract-token"
    payload = json.loads(request.content)
    requests.append(str(request.url))
    if deny_requests:
        return httpx2.Response(403, json={"error": {
            "code": "Forbidden", "message": "Offline authorization denial",
        }})
    if request.url.path.endswith("/embeddings"):
        assert str(request.url) == "https://offline.openai.azure.com/openai/v1/embeddings"
        assert payload["model"] == "embedding-deployment"
        return httpx2.Response(200, json={
            "object": "list", "model": payload["model"],
            "data": [{"object": "embedding", "index": 0, "embedding": [0.1, 0.2, 0.3]}],
            "usage": {"prompt_tokens": 1, "total_tokens": 1},
        })
    assert str(request.url) == (
        "https://offline.services.ai.azure.com/api/projects/runtime-test/openai/v1/responses"
    )
    assert payload["model"] == "chat-deployment"
    if payload.get("tools"):
        assert payload["tools"][0]["type"] == "function"
        assert payload["tools"][0]["name"] == "get_company"
        if isinstance(payload["input"], list):
            assert payload["input"][0]["call_id"] == "company-call"
    response = {
        "id": f"resp_{len(requests)}", "created_at": 1, "object": "response",
        "status": "completed", "model": payload["model"],
        "output": [{
            "id": "message_1", "type": "message", "role": "assistant", "status": "completed",
            "content": [{"type": "output_text", "text": "Real SDK reply", "annotations": []}],
        }],
        "parallel_tool_calls": True, "tools": [], "tool_choice": "auto",
        "temperature": 1.0, "top_p": 1.0,
    }
    if payload.get("tools") and isinstance(payload["input"], str):
        response["output"] = [{
            "id": "function_1", "type": "function_call", "call_id": "company-call",
            "name": "get_company", "arguments": '{"path":{},"query":{"id":"contoso"},"body":null}',
        }]
    if payload.get("stream"):
        events = [
            {"type": "response.created", "sequence_number": 0, "response": response},
            {
                "type": "response.output_text.delta", "sequence_number": 1,
                "item_id": "message_1", "output_index": 0, "content_index": 0,
                "delta": "Real SDK reply", "logprobs": [],
            },
            {"type": "response.completed", "sequence_number": 2, "response": response},
        ]
        data = "".join(
            f"event: {event['type']}\ndata: {json.dumps(event)}\n\n" for event in events
        ) + "data: [DONE]\n\n"
        return httpx2.Response(200, headers={"content-type": "text/event-stream"}, content=data)
    return httpx2.Response(200, json=response)


def http_client():
    return httpx2.AsyncClient(transport=httpx2.MockTransport(respond))


class OfflineProject(AIProjectClient):
    def get_openai_client(self, **kwargs):
        client = super().get_openai_client(http_client=http_client(), **kwargs)
        clients.append(client)
        return client


def resource_client(**kwargs):
    client = AsyncOpenAI(http_client=http_client(), **kwargs)
    clients.append(client)
    return client


async def main():
    global deny_requests
    config_paths = sorted(
        config_path for directory in ROOT.iterdir() for config_path in directory.glob("config.py")
    )
    for config_path in config_paths:
        family = config_path.parent.name
        spec = importlib.util.spec_from_file_location(f"config_{family}", config_path)
        config = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(config)
        local = config.create_foundry_credential()
        assert isinstance(local, AzureCliCredential)
        await local.close()
        os.environ["RUNNING_ON_AZURE"] = "1"
        deployed = config.create_foundry_credential()
        assert isinstance(deployed, ManagedIdentityCredential)
        await deployed.close()
        os.environ.pop("RUNNING_ON_AZURE")
        config.create_foundry_credential = Credential
        config.AIProjectClient = OfflineProject
        options = dict(input="hello", instructions="Reply helpfully.")
        if family == "custom-copilot-basic":
            general = config
            deltas = []
            options["on_delta"] = deltas.append
        if family == "custom-copilot-rag-custom-api":
            options["tools"] = [dict(
                type="function", name="get_company", description="Get company",
                parameters={"type": "object", "properties": {}},
            )]
            tool_response = await config.create_foundry_response(**options)
            call = tool_response.output[0]
            assert call.type == "function_call" and call.name == "get_company"
            assert json.loads(call.arguments)["query"] == {"id": "contoso"}
            options["previous_response_id"] = tool_response.id
            options["input"] = [dict(
                type="function_call_output", call_id=call.call_id, output="Contoso"
            )]
        response = await config.create_foundry_response(**options)
        assert response.output_text == "Real SDK reply"
        if family == "custom-copilot-basic":
            assert deltas == ["Real SDK reply"]
        if family == "custom-copilot-rag-azure-ai-search":
            config.AsyncOpenAI = resource_client
            assert await config.get_foundry_embedding("company") == [0.1, 0.2, 0.3]
        assert all(client.is_closed() for client in clients), "Close every actual SDK client"
        assert all(credential.closed for credential in credentials)
    deny_requests = True
    try:
        await general.create_foundry_response(input="denied", instructions="Reply helpfully.")
    except PermissionDeniedError:
        pass
    else:
        raise AssertionError("Preserve real SDK authorization failures, never model-key fallback")
    assert all(client.is_closed() for client in clients), "Close actual clients on authorization failure"
    assert all(credential.closed for credential in credentials)
    assert len(requests) == 8, "Exercise five scoped clients, tools, embeddings and authorization failure"
    print("Real SDK Responses/streaming/tools/embeddings/denial/cleanup: 8 offline requests passed")
    print({name: version(name) for name in ("azure-ai-projects", "azure-identity", "openai")})


asyncio.run(main())
